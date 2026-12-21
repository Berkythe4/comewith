// dj-ext-calendar - shows an artist's OWN calendars (Google / Apple / Outlook) inside the booking tool (2026-12-21).
// The artist pastes the calendar's private "iCal / ICS" link in Settings; it is stored in their own dj_settings row
// (owner-only). This function reads those links for the signed-in caller only, fetches each one, and returns the
// events in a window. Nothing is stored and nothing is written back: one-way, read-only, no OAuth.
// Deployed --no-verify-jwt (like dj-invoice): the caller is checked here with auth.getUser.
import { createClient } from "npm:@supabase/supabase-js@2";
import { readIcs } from "./ics.ts";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const json = (b: unknown, s = 200) => new Response(JSON.stringify(b), { status: s, headers: { ...CORS, "Content-Type": "application/json" } });
const MAX_BYTES = 5_000_000;

// Only real public hosts over https: no IP literals, no localhost, no internal names.
export function safeUrl(raw: string): URL | null {
  let s = String(raw || "").trim();
  if (/^webcals?:\/\//i.test(s)) s = s.replace(/^webcals?:\/\//i, "https://");
  let u: URL; try { u = new URL(s); } catch { return null; }
  if (u.protocol !== "https:" || u.username || u.password || (u.port && u.port !== "443")) return null;
  const h = u.hostname.toLowerCase();
  if (!h.includes(".") || /^[\d.]+$/.test(h) || h.includes(":") || h === "localhost" || /\.(local|internal|localhost)$/.test(h)) return null;
  return u;
}

async function fetchCal(url: URL): Promise<string> {
  const r = await fetch(url, { headers: { Accept: "text/calendar, */*" }, redirect: "follow", signal: AbortSignal.timeout(9000) });
  if (r.status === 404 || r.status === 410) throw new Error("the calendar link no longer works (it may have been reset)");
  if (r.status === 401 || r.status === 403) throw new Error("that calendar isn’t shared — use its private/secret iCal link");
  if (!r.ok) throw new Error(`the calendar answered ${r.status}`);
  const reader = r.body!.getReader(), chunks: Uint8Array[] = []; let n = 0;
  for (;;) { const { done, value } = await reader.read(); if (done) break; n += value.length; if (n > MAX_BYTES) { reader.cancel(); throw new Error("that calendar is too big to read"); } chunks.push(value); }
  const all = new Uint8Array(n); let o = 0; for (const c of chunks) { all.set(c, o); o += c.length; }
  return new TextDecoder().decode(all);
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: CORS });
  if (req.method !== "POST") return json({ error: "POST only" }, 405);
  const admin = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);
  const jwt = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
  const { data: who } = await admin.auth.getUser(jwt);
  if (!who?.user) return json({ error: "sign in first" }, 401);
  const body = await req.json().catch(() => ({}));
  const now = Date.now(), from = Date.parse(body.from) || now - 62 * 86400000, to = Date.parse(body.to) || now + 400 * 86400000;
  if (to <= from || to - from > 800 * 86400000) return json({ error: "window too large" }, 400);
  let tz = "America/New_York"; try { if (body.tz) { new Intl.DateTimeFormat("en-US", { timeZone: body.tz }); tz = body.tz; } } catch { /* keep default */ }
  const { data: st, error } = await admin.from("dj_settings").select("ext_calendars").eq("owner_user_id", who.user.id).maybeSingle();
  if (error) return json({ error: error.message }, 500);
  const cals = Array.isArray(st?.ext_calendars) ? st!.ext_calendars.slice(0, 5) : [];
  const results = await Promise.all(cals.map(async (c: { label?: string; url?: string }, i: number) => {
    const label = String(c?.label || `Calendar ${i + 1}`).slice(0, 60), u = safeUrl(c?.url || "");
    if (!u) return { i, label, ok: false, error: "that isn’t a usable https calendar link", events: [] };
    try {
      const events = readIcs(await fetchCal(u), from, to, tz);
      return { i, label, ok: true, count: events.length, events };
    } catch (e) { return { i, label, ok: false, error: (e as Error).message || String(e), events: [] }; }
  }));
  return json({
    calendars: results.map(({ i, label, ok, error, count }) => ({ i, label, ok, error: error || null, count: count ?? 0 })),
    events: results.flatMap((r) => r.events.map((e) => ({ ...e, cal: r.i }))),
  });
});
