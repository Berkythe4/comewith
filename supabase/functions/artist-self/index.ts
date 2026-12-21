// artist-self
//
// Public, token-gated self-service for artist profiles. An artist opens
// artist-edit.html?token=<edit_token> and this function lets them read + update
// their own bio/socials/photo without a login. The token = actors.edit_token.
// Deployed with --no-verify-jwt (the artist is anonymous); the publishable key
// is still required as the gateway apikey.

import { createClient } from "npm:@supabase/supabase-js@2";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const ALLOWED = ["bio", "instagram", "soundcloud", "tiktok", "website", "based_in", "genres"];
// Extra profile links (284), stored together in actors.socials. Only these keys, only http(s) links.
const SOCIAL_KEYS = ["spotify", "youtube", "bandcamp", "mixcloud", "beatport", "resident_advisor", "apple_music"];

function err(s: number, m: string) {
  return new Response(JSON.stringify({ error: m }), { status: s, headers: JH });
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");

  const b = await req.json().catch(() => ({}));
  const token = (b.token || "").toString().trim();

  const SUPA = Deno.env.get("SUPABASE_URL")!;
  const admin = createClient(SUPA, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);

  // Two ways in, same fields: the private edit link (token), or a signed-in artist from
  // bookings.html (their JWT; the actor whose user_id is them). 2026-12-20.
  const cols = "id, display_name, bio, instagram, soundcloud, tiktok, website, photo_path, deleted_at, socials, based_in, genres, public_profile";
  let a: Record<string, any> | null = null;
  if (token) {
    a = (await admin.from("actors").select(cols).eq("edit_token", token).maybeSingle()).data;
  } else if (b.session === true) {
    const jwt = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
    const { data: who } = await admin.auth.getUser(jwt);
    if (!who?.user) return err(401, "Please sign in again.");
    a = (await admin.from("actors").select(cols).eq("user_id", who.user.id).is("deleted_at", null)
      .order("created_at").limit(1).maybeSingle()).data;
  } else return err(400, "token required");
  if (!a || a.deleted_at) return err(404, "This link is invalid or has expired.");

  const photoUrl = (p: string | null) => p ? `${SUPA}/storage/v1/object/public/event-photos/${p}` : null;
  const action = (b.action || "get").toString();

  if (action === "get") {
    return new Response(JSON.stringify({ ok: true, artist: {
      display_name: a.display_name, bio: a.bio, instagram: a.instagram,
      soundcloud: a.soundcloud, tiktok: a.tiktok, website: a.website, photo_url: photoUrl(a.photo_path),
      socials: a.socials || {}, based_in: a.based_in, genres: a.genres, public_profile: a.public_profile,
    } }), { headers: JH });
  }

  if (action === "save") {
    const patch: Record<string, unknown> = {};
    for (const f of ALLOWED) if (f in b) { const v = (b[f] == null ? "" : String(b[f])).trim().slice(0, f === "bio" ? 4000 : 300); patch[f] = v || null; }
    if (b.socials && typeof b.socials === "object") {
      const s: Record<string, string> = {};
      for (const k of SOCIAL_KEYS) {
        const v = String((b.socials as Record<string, unknown>)[k] ?? "").trim();
        if (!v) continue;
        const url = /^https?:\/\//i.test(v) ? v : "https://" + v;
        try { new URL(url); } catch { return err(400, `That ${k.replace("_", " ")} link doesn't look right.`); }
        s[k] = url.slice(0, 300);
      }
      patch.socials = s;
    }
    const { error } = await admin.from("actors").update(patch).eq("id", a.id);
    if (error) { console.error("artist-self save failed:", error.message); return err(500, "Could not save — please try again."); }
    return new Response(JSON.stringify({ ok: true }), { headers: JH });
  }

  if (action === "photo") {
    const dataUrl = (b.dataUrl || "").toString();
    const m = dataUrl.match(/^data:(image\/[a-z+]+);base64,(.+)$/i);
    if (!m) return err(400, "Could not read that image.");
    const mime = m[1];
    if (![...atob(m[2])].length) return err(400, "Empty image.");
    const bytes = Uint8Array.from(atob(m[2]), (c) => c.charCodeAt(0));
    if (bytes.length > 8 * 1024 * 1024) return err(413, "Image too large.");
    const ext = mime.includes("png") ? "png" : mime.includes("webp") ? "webp" : "jpg";
    const path = `artist/${a.id}/${Date.now()}_self.${ext}`;
    const { error: upErr } = await admin.storage.from("event-photos").upload(path, bytes, { contentType: mime, upsert: true });
    if (upErr) { console.error("artist-self photo upload failed:", upErr.message); return err(500, "Photo upload failed — please try again."); }
    await admin.from("actors").update({ photo_path: path }).eq("id", a.id);
    return new Response(JSON.stringify({ ok: true, photo_url: photoUrl(path) }), { headers: JH });
  }

  if (action === "photo_remove") {
    await admin.from("actors").update({ photo_path: null }).eq("id", a.id);
    return new Response(JSON.stringify({ ok: true, photo_url: null }), { headers: JH });
  }

  return err(400, "unknown action");
});
