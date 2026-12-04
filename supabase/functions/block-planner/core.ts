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
  "c_067b1bc199bc02eb4dfca31c63bfa61463e7e63e7a06434a0b1e072be67c1c14@group.calendar.google.com": { label: "Consulting", bucket: "consulting" },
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
  while (i < lines.length && /^[☐☑] /.test(lines[i])) i++;
  if (i > 0) {
    // a checklist we wrote is always followed by the separator line
    if (lines[i] === SEPARATOR) i++;
    s = lines.slice(i).join("\n");
  }
  s = s.replace(LINK_RE, "");
  return s.replace(/^\n+/, "").replace(/\s+$/, "");
}

export interface ChecklistItem { title: string; done: boolean; chip: string }

const MAX_ITEMS = 60;
export function checklistLine(it: ChecklistItem): string {
  const title = String(it.title || "(untitled)").replace(/\s+/g, " ").trim().slice(0, 200);
  return `${it.done ? CHECK_DONE : CHECK_OPEN} ${title} — ${it.chip}`;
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
