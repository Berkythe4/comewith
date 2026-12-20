// dj-account
//
// Master-admin-only: turn an artist (an actor) into a user of the booking tool (bookings.html).
// Called from the dashboard's artist profile editor ("Booking tool login").
//
// Actions (POST JSON, caller's JWT required - deployed WITH verify_jwt):
//   status { actor_id }            -> { linked, email_on_file, last_sign_in_at, invited_at }
//   invite { actor_id, email? }    -> links an existing account with that email (no email sent), or sends
//                                     ONE Supabase invite whose link opens bookings.html (set a password).
//                                     `email` is only used when the actor has none on file; it is saved.
//   resend { actor_id }            -> emails a password link (recovery) to the linked login.
//
// Rules, enforced here because this runs as service role (CLAUDE.md "Roles"):
//   * caller must be master_admin and not deactivated.
//   * an account already linked to a DIFFERENT actor is refused (one login, one artist).
//   * the site owner's email is refused for any actor but the owner's own (invite-user does the same).
//   * actors.user_id is also the staff alias link (KRNeY -> Martin), so there is no "unlink" here:
//     removing it would break gig roll-ups. Do that by hand if ever needed.
//   * profiles.role stays 'customer' for new logins. dj_is_artist() is what unlocks the tool.
// Auth email is capped at 2/hour project-wide until custom SMTP exists; a 429 is reported as such.

import { createClient } from "npm:@supabase/supabase-js@2";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const REDIRECT = "https://comewith.org/bookings.html";

const out = (body: unknown, status = 200) => new Response(JSON.stringify(body), { status, headers: JH });
const err = (status: number, error: string) => out({ error }, status);
const capMsg = (m: string) => /rate|429|too many/i.test(m)
  ? "Auth email limit hit (2 an hour for the whole project until custom SMTP is set up). Try again later."
  : m;

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");
  const SUPA = Deno.env.get("SUPABASE_URL")!;
  const admin = createClient(SUPA, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);

  // Caller must be a live master_admin.
  const jwt = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
  const { data: who } = await admin.auth.getUser(jwt);
  if (!who?.user) return err(401, "Sign in first.");
  const { data: me } = await admin.from("profiles").select("role, deleted_at").eq("id", who.user.id).maybeSingle();
  if (!me || me.deleted_at || me.role !== "master_admin") return err(403, "Master admin only.");

  const b = await req.json().catch(() => ({}));
  const action = String(b.action || "");
  const actorId = String(b.actor_id || "");
  if (!UUID.test(actorId)) return err(400, "actor_id required");
  const { data: actor } = await admin.from("actors").select("id, display_name, email, user_id, deleted_at").eq("id", actorId).maybeSingle();
  if (!actor || actor.deleted_at) return err(404, "Artist not found.");

  const userOf = async (id: string) => (await admin.auth.admin.getUserById(id)).data?.user ?? null;

  if (action === "status") {
    const u = actor.user_id ? await userOf(actor.user_id) : null;
    return out({ linked: !!actor.user_id, email_on_file: !!actor.email, login_email: u?.email ?? null,
      last_sign_in_at: u?.last_sign_in_at ?? null, invited_at: u?.invited_at ?? null });
  }

  if (action === "resend") {
    if (!actor.user_id) return err(400, "This artist has no login yet. Use Give login.");
    const u = await userOf(actor.user_id);
    if (!u?.email) return err(400, "The linked login has no email.");
    const anon = createClient(SUPA, Deno.env.get("SUPABASE_ANON_KEY") || Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);
    const { error } = await anon.auth.resetPasswordForEmail(u.email, { redirectTo: REDIRECT });
    if (error) return err(502, capMsg(error.message));
    return out({ ok: true, sent: "password_link" });
  }

  if (action !== "invite") return err(400, "unknown action");
  if (actor.user_id) return err(409, `${actor.display_name} already has a login.`);

  let email = String(actor.email || "").trim().toLowerCase();
  const given = String(b.email || "").trim().toLowerCase();
  if (!email) {
    if (!EMAIL.test(given)) return err(400, "No email on file for this artist. Enter one.");
    email = given;
  }
  if (!EMAIL.test(email)) return err(400, "The email on file doesn't look valid. Fix it on the artist first.");

  // The owner's email may only ever belong to the owner's own actor (and that one is already linked).
  const { data: owner } = await admin.from("profiles").select("id").eq("is_owner", true).maybeSingle();
  if (owner) {
    const ou = await userOf(owner.id);
    if (ou?.email && ou.email.toLowerCase() === email) return err(403, "That is the site owner's email.");
  }

  // Existing account with this email? (listUsers has no email filter; scan pages.)
  let existing: { id: string } | null = null;
  for (let page = 1; page <= 50 && !existing; page++) {
    const { data, error } = await admin.auth.admin.listUsers({ page, perPage: 200 });
    if (error) return err(502, error.message);
    existing = data.users.find((u) => (u.email || "").toLowerCase() === email) ?? null;
    if (data.users.length < 200) break;
  }
  if (existing) {
    const { data: other } = await admin.from("actors").select("display_name").eq("user_id", existing.id).is("deleted_at", null).maybeSingle();
    if (other) return err(409, `That login already belongs to ${other.display_name}.`);
  }

  let uid = existing?.id ?? null, sent = false;
  if (!uid) {
    const { data, error } = await admin.auth.admin.inviteUserByEmail(email, { redirectTo: REDIRECT, data: { invited_for: "bookings" } });
    if (error || !data?.user) return err(502, capMsg(error?.message || "Invite failed."));
    uid = data.user.id; sent = true;
  }

  const patch: Record<string, unknown> = { user_id: uid };
  if (!actor.email) patch.email = email;
  const { data: upd, error: ue } = await admin.from("actors").update(patch).eq("id", actor.id).is("user_id", null).select("id");
  if (ue || !upd?.length) return err(500, "Login made but linking failed: " + (ue?.message || "artist changed underneath") + ". Retry Give login; it will link the existing account.");
  return out({ ok: true, linked_existing: !sent, invite_sent: sent });
});
