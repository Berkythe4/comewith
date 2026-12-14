// block-planner / core.ts — pure rules, no network, no database.
//
// Everything here is unit-tested (core.test.ts, `node --test`). The rules that
// protect Keith's calendars live here so they can be tested without Google:
//   * the calendar allowlist (a write anywhere else is refused before any call)
//   * the patch body (description ONLY — never reminders, never the series)
//   * the checklist decoration, which must round-trip: strip(build(base)) == base,
//     and the planner_key line must survive every write.

export const PLANNER_URL = "https://comewith.org/planner";

// The ONLY calendars the planner reads or writes. Mirrors public.planner_calendars
// (258); the FK there is the second lock. Holidays and anything else Keith is
// subscribed to are never touched.
export const ALLOWED_CALENDARS: Record<string, { label: string; bucket: string }> = {
  "46aa89f63f031880a8f7913033cf2f19d90d9fea72fd262bceeaf1f8ab88191f@group.calendar.google.com": { label: "Come With", bucket: "come_with" },
  "0274dbf4f76acc16ea7f58a4e1bee7c9944503c98f723adc068e8ead6c498f2c@group.calendar.google.com": { label: "Dance Infusion", bucket: "dance_infusion" },
  "c_067b1bc199bc02eb4dfca31c63bfa61463e7e63e7a06434a0b1e072be67c1c14@group.calendar.google.com": { label: "JSD Consulting", bucket: "consulting" },
  // 268 (2026-12-14): Keith moved the Dev series off Consulting onto its own calendar.
  "c_e14a9ebeba2036b9aa7f653290f31900089fd68e467e587809e7ff20f4c98712@group.calendar.google.com": { label: "Dev Work", bucket: "dev" },
  "berky@comewith.org": { label: "Keith", bucket: "keith" },
};

export const PLANNER_KEYS = [
  "week-plan", "midday", "dev", "job-search", "jsd-ffbj-admin", "jsd-ffbj-work", "flex", "relax",
  "make-music", "cwr-playlist", "cwr-record", "cwr-post", "cw-admin", "di", "martin",
] as const;

export class PlannerRefusal extends Error {
  code: string;
  constructor(code: string, msg: string) { super(msg); this.code = code; }
}

export function isAllowedCalendar(calendarId: unknown): boolean {
  return typeof calendarId === "string" && Object.prototype.hasOwnProperty.call(ALLOWED_CALENDARS, calendarId);
}
export function assertWritable(calendarId: unknown): void {
  if (!isAllowedCalendar(calendarId)) {
    throw new PlannerRefusal("calendar_not_allowed", `Refused: calendar ${String(calendarId)} is not on the planner's allowlist`);
  }
}

// Who may touch which Google calendar (264). Keith, the site owner: only the five
// calendars above. Everyone else: only their OWN main calendar, whose id is their
// sign-in email - never a shared calendar, never someone else's. Both locks are
// in code, so a wrong row in planner_calendars still cannot widen them.
export interface WriteScope { isSiteOwner: boolean; email: string }
export function isAllowedFor(calendarId: unknown, scope: WriteScope | null): boolean {
  if (!scope || typeof calendarId !== "string" || !calendarId) return false;
  if (scope.isSiteOwner) return isAllowedCalendar(calendarId);
  const email = String(scope.email || "").trim().toLowerCase();
  return !!email && email.endsWith("@comewith.org") && calendarId.toLowerCase() === email;
}
export function assertWritableFor(calendarId: unknown, scope: WriteScope | null): void {
  if (!isAllowedFor(calendarId, scope)) {
    throw new PlannerRefusal("calendar_not_allowed", `Refused: calendar ${String(calendarId)} is not one this planner may use`);
  }
}
// A planner-only block lives on this pseudo-calendar. It is never a Google id,
// so isAllowedFor() refuses every Google call against it.
export const plannerCalendarId = (userId: string) => `planner:${userId}`;

// The one body the planner ever sends to Google. Anything else (reminders,
// recurrence, times, attendees) is impossible by construction.
export const PATCH_FIELDS = ["description"] as const;
export function patchBody(description: string): { description: string } {
  if (typeof description !== "string") throw new PlannerRefusal("bad_description", "description must be text");
  if (description.length > 8000) throw new PlannerRefusal("too_long", "description over Google's 8 KB limit");
  return { description };
}

// ---- description parsing -----------------------------------------------------

// Google Calendar's web editor saves descriptions as HTML once someone formats
// them; the API then returns <br> and tags. Parse on plain text either way.
export function htmlToText(s: string): string {
  if (!/<\s*(br|p|div|li|ul|ol|b|i|u|a|span)\b/i.test(s)) return s;
  return s
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|li)>/gi, "\n")
    .replace(/<li[^>]*>/gi, "• ")
    .replace(/<a\s[^>]*href="([^"]*)"[^>]*>(.*?)<\/a>/gi, (_m, href, txt) => (txt === href ? href : `${txt} (${href})`))
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'")
    .replace(/&amp;/g, "&")
    .replace(/\n{3,}/g, "\n\n");
}

export function parsePlannerKey(desc: string | null | undefined): string | null {
  if (!desc) return null;
  const m = htmlToText(desc).match(/planner_key:\s*([a-z0-9][a-z0-9-]*)/i);
  return m ? m[1].toLowerCase() : null;
}

export const CHECK_OPEN = "☐";
export const CHECK_DONE = "☑";
export const SEPARATOR = "──────────";
const LINK_RE = /\n*Open in planner: \S+\s*$/;

// Remove what the planner added, leaving the description Keith wrote.
export function stripPlannerDecor(desc: string | null | undefined): string {
  if (!desc) return "";
  let s = htmlToText(desc).replace(/\r\n/g, "\n");
  const lines = s.split("\n");
  let i = 0;
  while (i < lines.length && /^[☐☑◐] /.test(lines[i])) i++;
  if (i > 0) {
    // a checklist we wrote is always followed by the separator line
    if (lines[i] === SEPARATOR) i++;
    s = lines.slice(i).join("\n");
  }
  s = s.replace(LINK_RE, "");
  return s.replace(/^\n+/, "").replace(/\s+$/, "");
}

export const CHECK_WORKED = "◐";
// worked = "worked on in this block, not finished" (264). done wins over worked.
export interface ChecklistItem { title: string; done: boolean; chip: string; worked?: boolean }

const MAX_ITEMS = 60;
export function checklistLine(it: ChecklistItem): string {
  const title = String(it.title || "(untitled)").replace(/\s+/g, " ").trim().slice(0, 200);
  const box = it.done ? CHECK_DONE : it.worked ? CHECK_WORKED : CHECK_OPEN;
  return `${box} ${title} — ${it.chip}${!it.done && it.worked ? " (worked on)" : ""}`;
}

// checklist, the original description, then the planner link. No tasks = the
// original description untouched (the block goes back to exactly what Keith wrote).
export function buildDescription(base: string, items: ChecklistItem[], blockId: string): string {
  const clean = stripPlannerDecor(base);
  if (!items.length) return clean;
  const shown = items.slice(0, MAX_ITEMS).map(checklistLine);
  if (items.length > MAX_ITEMS) shown.push(`${CHECK_OPEN} …and ${items.length - MAX_ITEMS} more in the planner — —`);
  const link = `Open in planner: ${PLANNER_URL}?block=${encodeURIComponent(blockId)}`;
  return `${shown.join("\n")}\n${SEPARATOR}\n${clean}${clean ? "\n\n" : ""}${link}`;
}

// A write must never lose the planner_key line. Checked on every write.
export function assertKeepsKey(before: string | null, after: string): void {
  const k = parsePlannerKey(before);
  if (k && parsePlannerKey(after) !== k) {
    throw new PlannerRefusal("key_lost", `Refused: the write would drop planner_key: ${k}`);
  }
}

// ---- time ----------------------------------------------------------------------

export const TZ = "America/New_York";
// Offset (minutes east of UTC) of `tz` at the given instant.
function tzOffsetMinutes(at: Date, tz: string): number {
  const parts = new Intl.DateTimeFormat("en-US", {
    timeZone: tz, hourCycle: "h23", year: "numeric", month: "2-digit", day: "2-digit",
    hour: "2-digit", minute: "2-digit", second: "2-digit",
  }).formatToParts(at);
  const g = (t: string) => Number(parts.find((p) => p.type === t)!.value);
  const asUtc = Date.UTC(g("year"), g("month") - 1, g("day"), g("hour"), g("minute"), g("second"));
  return Math.round((asUtc - at.getTime()) / 60000);
}
// Midnight of a calendar date in `tz`, as an ISO instant (all-day events).
export function zonedMidnight(date: string, tz = TZ): string {
  const [y, m, d] = date.split("-").map(Number);
  const guess = new Date(Date.UTC(y, m - 1, d, 0, 0, 0));
  const off = tzOffsetMinutes(guess, tz);
  return new Date(guess.getTime() - off * 60000).toISOString();
}

export function syncWindow(now: Date, fromDays = -7, toDays = 35): { timeMin: string; timeMax: string } {
  return {
    timeMin: new Date(now.getTime() + fromDays * 864e5).toISOString(),
    timeMax: new Date(now.getTime() + toDays * 864e5).toISOString(),
  };
}

// ---- GCal event -> planner_blocks row -------------------------------------------

export interface GEvent {
  id: string; status?: string; summary?: string; description?: string; htmlLink?: string;
  recurringEventId?: string; updated?: string;
  start?: { dateTime?: string; date?: string }; end?: { dateTime?: string; date?: string };
  originalStartTime?: { dateTime?: string; date?: string };
}

export function eventTimes(ev: GEvent): { start_at: string; end_at: string; all_day: boolean } | null {
  if (ev.start?.dateTime && ev.end?.dateTime) {
    return { start_at: new Date(ev.start.dateTime).toISOString(), end_at: new Date(ev.end.dateTime).toISOString(), all_day: false };
  }
  if (ev.start?.date && ev.end?.date) return { start_at: zonedMidnight(ev.start.date), end_at: zonedMidnight(ev.end.date), all_day: true };
  return null;
}

export function toBlockRow(ev: GEvent, calendarId: string, ownerId: string, nowIso: string) {
  const t = eventTimes(ev);
  if (!t) return null;
  const desc = ev.description || "";
  const ost = ev.originalStartTime?.dateTime ? new Date(ev.originalStartTime.dateTime).toISOString()
    : ev.originalStartTime?.date ? zonedMidnight(ev.originalStartTime.date) : null;
  return {
    gcal_event_id: ev.id,
    recurring_event_id: ev.recurringEventId || null,
    calendar_id: calendarId,
    planner_key: parsePlannerKey(desc),
    title: ev.summary || "",
    description_base: stripPlannerDecor(desc),
    html_link: ev.htmlLink || null,
    ...t,
    original_start_at: ost,
    gcal_updated: ev.updated || null,
    deleted_in_gcal: false,
    deleted_detected_at: null,
    owner_user_id: ownerId,
    synced_at: nowIso,
  };
}

// Did the instance move? (same instance id, new start or end)
export function movedFrom(prev: { start_at: string; end_at: string } | undefined, next: { start_at: string; end_at: string }): string | null {
  if (!prev) return null;
  const a = new Date(prev.start_at).getTime(), b = new Date(next.start_at).getTime();
  const c = new Date(prev.end_at).getTime(), d = new Date(next.end_at).getTime();
  return a !== b || c !== d ? new Date(a).toISOString() : null;
}

// Source -> chip on the checklist line. Unknown sources still render.
export const SOURCE_CHIP: Record<string, string> = { comewith: "CW", jsdops: "JSD" };
export function chipFor(source: string, project?: string | null): string {
  return project || SOURCE_CHIP[source] || source.toUpperCase();
}

// ---- repeating blocks the planner owns (264) --------------------------------------
// A series is "Admin, Mon + Wed, 9:00-11:00". Until it is put on Google, the
// planner makes its instances itself; afterwards Google is its home and the
// instances arrive by sync like any other block.

export interface Series {
  id: string; owner_user_id: string; title: string; planner_key: string;
  weekdays: number[];            // ISO: 1 = Monday .. 7 = Sunday
  start_time: string; end_time: string;   // 'HH:MM' or 'HH:MM:SS', New York time
  starts_on: string; ends_on: string | null; active: boolean;
  google_event_id?: string | null;
}

export function slugKey(title: string): string {
  const s = String(title || "").toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 40).replace(/-+$/, "");
  return s || "block";
}
export const isoWeekday = (date: string) => new Date(date + "T12:00:00Z").getUTCDay() || 7;
export function addDaysStr(date: string, n: number): string {
  const d = new Date(date + "T12:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10);
}
export function nyDate(at: Date): string {
  return new Intl.DateTimeFormat("en-CA", { timeZone: TZ, year: "numeric", month: "2-digit", day: "2-digit" }).format(at);
}
const hhmm = (t: string) => { const m = String(t).match(/^(\d{1,2}):(\d{2})/); if (!m) throw new PlannerRefusal("bad_time", `Bad time: ${t}`); return [Number(m[1]), Number(m[2])]; };
// Wall-clock time on a date in `tz`, as an ISO instant. Re-checks the offset at
// the answer so a block on a DST-change day lands at the time on the clock.
export function zonedTime(date: string, time: string, tz = TZ): string {
  const [y, mo, d] = date.split("-").map(Number);
  const [h, mi] = hhmm(time);
  const guess = Date.UTC(y, mo - 1, d, h, mi, 0);
  let off = tzOffsetMinutes(new Date(guess), tz);
  const off2 = tzOffsetMinutes(new Date(guess - off * 60000), tz);
  if (off2 !== off) off = off2;
  return new Date(guess - off * 60000).toISOString();
}

export const localBlockId = (seriesId: string, date: string) => `loc-${seriesId}-${date.replace(/-/g, "")}`;

// Every instance of a series between two New York dates (inclusive).
export function seriesInstances(s: Series, fromDate: string, toDate: string) {
  const out: { gcal_event_id: string; date: string; start_at: string; end_at: string }[] = [];
  if (!s.active || s.google_event_id) return out;
  const days = new Set(s.weekdays.map(Number));
  let d = fromDate < s.starts_on ? s.starts_on : fromDate;
  const last = s.ends_on && s.ends_on < toDate ? s.ends_on : toDate;
  for (let i = 0; d <= last && i < 400; i++, d = addDaysStr(d, 1)) {
    if (!days.has(isoWeekday(d))) continue;
    out.push({ gcal_event_id: localBlockId(s.id, d), date: d, start_at: zonedTime(d, s.start_time), end_at: zonedTime(d, s.end_time) });
  }
  return out;
}

// What the person typed, checked. Throws a PlannerRefusal with words they can act on.
export function validateSeries(input: any): { title: string; weekdays: number[]; start_time: string; end_time: string; color: string; ends_on: string | null } {
  const title = String(input?.title || "").replace(/\s+/g, " ").trim();
  if (!title || title.length > 80) throw new PlannerRefusal("bad_series", "Give the block a name (up to 80 characters)");
  const weekdays = [...new Set((Array.isArray(input?.weekdays) ? input.weekdays : []).map(Number))].filter((n) => Number.isInteger(n) && n >= 1 && n <= 7).sort() as number[];
  if (!weekdays.length) throw new PlannerRefusal("bad_series", "Pick at least one day");
  const re = /^([01]?\d|2[0-3]):[0-5]\d$/;
  const st = String(input?.start_time || "").slice(0, 5), en = String(input?.end_time || "").slice(0, 5);
  if (!re.test(st) || !re.test(en)) throw new PlannerRefusal("bad_series", "Times must look like 09:00");
  const [sh, sm] = hhmm(st), [eh, em] = hhmm(en);
  if (eh * 60 + em <= sh * 60 + sm) throw new PlannerRefusal("bad_series", "The block has to end after it starts (same day)");
  const color = /^#[0-9A-Fa-f]{6}$/.test(String(input?.color || "")) ? String(input.color) : "#E84A86";
  const ends_on = input?.ends_on && /^\d{4}-\d{2}-\d{2}$/.test(input.ends_on) ? input.ends_on : null;
  return { title, weekdays, start_time: st, end_time: en, color, ends_on };
}

// ---- putting a series on Google (the one INSERT the planner ever makes) -----------
// Fixed fields only. No attendees, no conference, no reminders (useDefault off and
// no overrides), so the person's phone does not start buzzing because of us.
export const INSERT_FIELDS = ["summary", "description", "start", "end", "recurrence", "reminders"] as const;
const BYDAY = ["", "MO", "TU", "WE", "TH", "FR", "SA", "SU"];
export function firstOccurrence(s: Series, today: string): string | null {
  let d = s.starts_on > today ? s.starts_on : today;
  for (let i = 0; i < 8; i++, d = addDaysStr(d, 1)) {
    if (s.ends_on && d > s.ends_on) return null;
    if (s.weekdays.map(Number).includes(isoWeekday(d))) return d;
  }
  return null;
}
export function seriesEventBody(s: Series, today: string) {
  const first = firstOccurrence(s, today);
  if (!first) throw new PlannerRefusal("no_occurrence", `${s.title} has no day left to put on Google`);
  const t = (x: string) => { const [h, m] = hhmm(x); return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}:00`; };
  const rule = `RRULE:FREQ=WEEKLY;BYDAY=${s.weekdays.map((n) => BYDAY[Number(n)]).join(",")}` +
    (s.ends_on ? `;UNTIL=${s.ends_on.replace(/-/g, "")}T235959Z` : "");
  return {
    summary: s.title,
    description: `Time block from the Come With planner.\nplanner_key: ${s.planner_key}`,
    start: { dateTime: `${first}T${t(s.start_time)}`, timeZone: TZ },
    end: { dateTime: `${first}T${t(s.end_time)}`, timeZone: TZ },
    recurrence: [rule],
    reminders: { useDefault: false, overrides: [] as unknown[] },
  };
}
export function assertInsertBody(body: Record<string, unknown>): void {
  const extra = Object.keys(body).filter((k) => !(INSERT_FIELDS as readonly string[]).includes(k));
  if (extra.length) throw new PlannerRefusal("bad_insert", `Refused: insert carries ${extra.join(", ")}`);
  const r = body.reminders as any;
  if (!r || r.useDefault !== false || (r.overrides && r.overrides.length)) throw new PlannerRefusal("bad_insert", "Refused: an insert may not add reminders");
  if (!parsePlannerKey(String(body.description || ""))) throw new PlannerRefusal("bad_insert", "Refused: an insert must carry its planner_key");
}
