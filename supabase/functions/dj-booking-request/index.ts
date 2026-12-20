// dj-booking-request
//
// The "Book me" form on artist.html. A promoter (anonymous) sends a request; it lands in the
// DJ's booking tool (bookings.html) as status 'inquiry', source 'request', and the DJ gets an
// email with reply-to set to the promoter.
//
// Deployed --no-verify-jwt (the sender has no login); the publishable key is still the
// gateway apikey. Runs as service role, so it enforces the rules itself:
//   * the artist must be public_profile AND booking_requests_open AND linked to a login;
//     a closed, private or unknown artist all get the SAME 404 (never confirm a profile exists).
//   * honeypot field `website` must be empty; 3 requests per sender email per artist per day,
//     30 per artist per day.
//   * it writes only the request fields. Fee, status, is_public are never taken from the form.
// A failed notification email never fails the request (the inquiry is already saved).
// Secrets: RESEND_API_KEY + FROM_EMAIL. Either missing = documented no-op (notified:false, reason).

import { createClient } from "npm:@supabase/supabase-js@2";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;

const err = (s: number, m: string) => new Response(JSON.stringify({ error: m }), { status: s, headers: JH });
const clip = (v: unknown, n: number) => { const s = (v == null ? "" : String(v)).trim(); return s ? s.slice(0, n) : null; };
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]!));

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");
  const b = await req.json().catch(() => ({}));

  if (clip(b.website, 10)) return new Response(JSON.stringify({ ok: true }), { headers: JH }); // honeypot: pretend
  const actorId = clip(b.actor_id, 40) || "";
  const name = clip(b.name, 120), sender = clip(b.email, 200)?.toLowerCase() || null;
  if (!UUID.test(actorId)) return err(404, "This artist isn't taking booking requests here.");
  if (!name) return err(400, "Please add your name.");
  if (!sender || !EMAIL.test(sender)) return err(400, "Please add a valid email so the artist can reply.");
  const date = clip(b.event_date, 10);
  if (date && !ISO_DATE.test(date)) return err(400, "Please pick a valid date.");

  const SUPA = Deno.env.get("SUPABASE_URL")!;
  const admin = createClient(SUPA, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);

  const { data: a } = await admin.from("actors")
    .select("id, display_name, user_id, public_profile, booking_requests_open, deleted_at")
    .eq("id", actorId).maybeSingle();
  if (!a || a.deleted_at || !a.public_profile || !a.booking_requests_open || !a.user_id) {
    return err(404, "This artist isn't taking booking requests here.");
  }

  const since = new Date(Date.now() - 864e5).toISOString();
  const [{ count: bySender }, { count: byArtist }] = await Promise.all([
    admin.from("dj_bookings").select("id", { count: "exact", head: true })
      .eq("actor_id", a.id).eq("source", "request").eq("promoter_email", sender).gte("created_at", since),
    admin.from("dj_bookings").select("id", { count: "exact", head: true })
      .eq("actor_id", a.id).eq("source", "request").gte("created_at", since),
  ]);
  if ((bySender ?? 0) >= 3 || (byArtist ?? 0) >= 30) {
    return err(429, "We've already passed on your request. The artist will be in touch.");
  }

  const row = {
    owner_user_id: a.user_id, actor_id: a.id, status: "inquiry", source: "request",
    promoter_name: name, promoter_email: sender,
    promoter_phone: clip(b.phone, 40), promoter_company: clip(b.company, 120),
    event_date: date, event_name: clip(b.event_name, 160), venue_name: clip(b.venue, 160),
    city: clip(b.city, 80), request_message: clip(b.message, 3000),
  };
  // The sender joins the artist's own contact list (matched on email), so a reply, a booking and an
  // invoice all point at one person. Never fails the request.
  let contact_id: string | null = null;
  try {
    const { data: c } = await admin.from("dj_contacts").select("id").eq("owner_user_id", a.user_id)
      .eq("email", sender).is("deleted_at", null).limit(1).maybeSingle();
    if (c) contact_id = c.id;
    else {
      const { data: n } = await admin.from("dj_contacts").insert({
        owner_user_id: a.user_id, kind: "person", display_name: name, company: row.promoter_company,
        email: sender, phone: row.promoter_phone, city: row.city, roles: ["promoter"], notes: "Added from a booking request on your profile.",
      }).select("id").single();
      contact_id = n?.id ?? null;
    }
  } catch (e) { console.error("dj-booking-request contact:", (e as Error).message); }

  const { error } = await admin.from("dj_bookings").insert({ ...row, contact_id });
  if (error) { console.error("dj-booking-request insert:", error.message); return err(500, "Could not send. Please try again."); }

  // Notify the DJ. Best effort; a missing secret is reported, never thrown.
  const key = Deno.env.get("RESEND_API_KEY"), from = Deno.env.get("FROM_EMAIL");
  if (!key || !from) return new Response(JSON.stringify({ ok: true, notified: false, reason: "email not configured" }), { headers: JH });
  let notified = false;
  try {
    const { data: u } = await admin.auth.admin.getUserById(a.user_id);
    const to = u?.user?.email;
    if (to) {
      const lines = [
        ["From", `${name}${row.promoter_company ? " (" + row.promoter_company + ")" : ""}`],
        ["Email", sender], ["Phone", row.promoter_phone], ["Date", date],
        ["Event", row.event_name], ["Venue", row.venue_name], ["City", row.city],
      ].filter(([, v]) => v).map(([k, v]) => `<tr><td style="color:#777;padding:2px 12px 2px 0">${k}</td><td>${esc(String(v))}</td></tr>`).join("");
      const html = `<p>You have a new booking request through your Come With profile.</p><table>${lines}</table>` +
        (row.request_message ? `<p style="white-space:pre-wrap;border-left:3px solid #a7e02e;padding-left:10px">${esc(row.request_message)}</p>` : "") +
        `<p>Reply to this email to answer ${esc(name)} directly, or open <a href="https://comewith.org/bookings.html">your bookings</a>.</p>`;
      const r = await fetch("https://api.resend.com/emails", {
        method: "POST",
        headers: { Authorization: `Bearer ${key}`, "Content-Type": "application/json" },
        body: JSON.stringify({ from, to, reply_to: sender, subject: `Booking request: ${row.event_name || row.venue_name || name}${date ? " · " + date : ""}`, html }),
      });
      notified = r.ok;
      if (!r.ok) console.error("dj-booking-request email:", r.status, await r.text());
    }
  } catch (e) { console.error("dj-booking-request notify:", (e as Error).message); }
  return new Response(JSON.stringify({ ok: true, notified }), { headers: JH });
});
