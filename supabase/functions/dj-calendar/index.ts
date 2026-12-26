// dj-calendar
//
// An artist's bookings as a calendar FEED (iCalendar), so Google / Apple / Outlook can subscribe to it:
//   https://<project>.supabase.co/functions/v1/dj-calendar?t=<dj_settings.calendar_token>
// One-way (Come With -> their calendar). Google re-reads a subscribed feed every few hours; that is Google's
// schedule, not ours. Two-way sync needs a published Google OAuth app (the planner's is Internal = comewith.org
// accounts only) - parked until Google verification.
//
// Deployed --no-verify-jwt: a calendar app cannot send a key. The token IS the credential; the artist can
// replace it (dj_rotate_calendar_token) and the old link dies. An unknown token gets 404.
// PRIVACY: the feed carries what a calendar needs - status, event, venue, set time, the contact's NAME. Never
// fees, payments, emails, phones or notes: a calendar is shared and synced far more widely than this tool.

import { createClient } from "npm:@supabase/supabase-js@2";

const STATUS = { inquiry: "Inquiry", hold: "Hold", confirmed: "", played: "", declined: "", cancelled: "" } as Record<string, string>;
const ENG = { dj_set: "DJ set", radio: "Radio show", live: "Live", hosting: "Hosting", production: "Production", other: "Work" } as Record<string, string>;

const icsText = (s: string) => s.replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\r?\n/g, "\\n");
const fold = (line: string) => { const out: string[] = []; let s = line; while (s.length > 74) { out.push(s.slice(0, 74)); s = " " + s.slice(74); } out.push(s); return out.join("\r\n"); };
const ymd = (d: string) => d.replace(/-/g, "");
const addDays = (d: string, n: number) => { const t = new Date(d + "T00:00:00Z"); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); };
const hm = (t: string) => t.slice(0, 5).replace(":", "") + "00";
// "22:00" -> "10 PM", "22:30" -> "10:30 PM"; a span prints "10 PM–2 AM".
const ampm = (t: string) => { const [h, m] = t.slice(0, 5).split(":").map(Number); return `${h % 12 || 12}${m ? ":" + String(m).padStart(2, "0") : ""} ${h < 12 ? "AM" : "PM"}`; };
const span = (a: string, b: string | null) => ampm(a) + (b ? "–" + ampm(b) : "");

Deno.serve(async (req) => {
  const url = new URL(req.url);
  const token = url.searchParams.get("t") || "";
  if (!/^[0-9a-f-]{36}$/i.test(token)) return new Response("Not found", { status: 404 });
  const a = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);
  const { data: st } = await a.from("dj_settings").select("owner_user_id").eq("calendar_token", token).maybeSingle();
  if (!st) return new Response("Not found", { status: 404 });
  const [{ data: rows }, { data: actor }] = await Promise.all([
    a.from("dj_bookings").select("id, status, engagement, event_date, set_start, set_end, show_start, show_end, event_name, venue_name, city, promoter_name, promoter_company, updated_at")
      .eq("owner_user_id", st.owner_user_id).is("deleted_at", null).not("event_date", "is", null)
      .in("status", ["inquiry", "hold", "confirmed", "played"]).order("event_date").limit(2000),
    a.from("actors").select("display_name").eq("user_id", st.owner_user_id).is("deleted_at", null).order("created_at").limit(1).maybeSingle(),
  ]);
  const stamp = new Date().toISOString().replace(/[-:]/g, "").replace(/\.\d+/, "");
  const out = [
    "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Come With//Artist bookings//EN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH",
    `X-WR-CALNAME:${icsText((actor?.display_name || "My") + " · Come With bookings")}`, "X-PUBLISHED-TTL:PT1H", "REFRESH-INTERVAL;VALUE=DURATION:PT1H",
  ];
  for (const b of rows || []) {
    const name = b.event_name || b.venue_name || "Booking";
    const pre = STATUS[b.status] ? `[${STATUS[b.status]}] ` : "";
    const eng = b.engagement && b.engagement !== "dj_set" ? ` (${ENG[b.engagement] || "Work"})` : "";
    const summary = `${pre}${name}${b.event_name && b.venue_name ? " @ " + b.venue_name : ""}${eng}`;
    const desc = [
      STATUS[b.status] ? `Status: ${STATUS[b.status]}` : `Status: ${b.status === "played" ? "Played" : "Confirmed"}`,
      b.set_start ? `Set: ${span(b.set_start, b.set_end)}` : "",
      b.show_start ? `Show: ${span(b.show_start, b.show_end)}` : "",
      b.promoter_name || b.promoter_company ? `Contact: ${[b.promoter_name, b.promoter_company].filter(Boolean).join(", ")}` : "",
      "Open in Come With: https://comewith.org/bookings.html",
    ].filter(Boolean).join("\n");
    out.push("BEGIN:VEVENT", `UID:${b.id}@bookings.comewith.org`, `DTSTAMP:${stamp}`);
    // The calendar block is the SET when there is one, else the show (275); both are listed in the description.
    const [st, en] = b.set_start ? [b.set_start, b.set_end] : [b.show_start, b.show_end];
    if (st) {
      // Floating local time (no Z): the calendar shows it in the artist's own timezone.
      const endDay = en && en <= st ? addDays(b.event_date, 1) : b.event_date;
      out.push(`DTSTART:${ymd(b.event_date)}T${hm(st)}`);
      out.push(en ? `DTEND:${ymd(endDay)}T${hm(en)}` : "DURATION:PT2H");
    } else {
      out.push(`DTSTART;VALUE=DATE:${ymd(b.event_date)}`, `DTEND;VALUE=DATE:${ymd(addDays(b.event_date, 1))}`);
    }
    out.push(fold(`SUMMARY:${icsText(summary)}`));
    const loc = [b.venue_name, b.city].filter(Boolean).join(", ");
    if (loc) out.push(fold(`LOCATION:${icsText(loc)}`));
    out.push(fold(`DESCRIPTION:${icsText(desc)}`), `STATUS:${b.status === "confirmed" || b.status === "played" ? "CONFIRMED" : "TENTATIVE"}`, "END:VEVENT");
  }
  out.push("END:VCALENDAR");
  return new Response(out.join("\r\n") + "\r\n", {
    headers: { "Content-Type": "text/calendar; charset=utf-8", "Content-Disposition": 'inline; filename="bookings.ics"', "Cache-Control": "private, max-age=300" },
  });
});
