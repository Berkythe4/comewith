// ics.ts - a small iCalendar reader for the DJ tool's "bring your own calendar" (2026-12-21).
// Reads a published calendar (Google secret iCal address, iCloud public link, Outlook ICS link) and returns
// the events in a window as UTC instants (timed) or dates (all-day). Recurring events are expanded for the
// common rules (DAILY / WEEKLY with BYDAY / MONTHLY by date or nth weekday / YEARLY, INTERVAL, COUNT, UNTIL,
// EXDATE, moved instances via RECURRENCE-ID). Anything stranger is shown once, at its first date, rather
// than guessed at.

export type ExtEvent = { start: string; end: string | null; allDay: boolean; title: string };
type Wall = { y: number; m: number; d: number; h: number; mi: number; s: number };
type Prop = { name: string; params: Record<string, string>; value: string };

// Outlook publishes Windows zone names; Intl only knows IANA ones.
const WIN_TZ: Record<string, string> = {
  "Eastern Standard Time": "America/New_York", "Central Standard Time": "America/Chicago", "Mountain Standard Time": "America/Denver",
  "US Mountain Standard Time": "America/Phoenix", "Pacific Standard Time": "America/Los_Angeles", "Alaskan Standard Time": "America/Anchorage",
  "Hawaiian Standard Time": "Pacific/Honolulu", "Atlantic Standard Time": "America/Halifax", "GMT Standard Time": "Europe/London",
  "W. Europe Standard Time": "Europe/Berlin", "Romance Standard Time": "Europe/Paris", "Central Europe Standard Time": "Europe/Budapest",
  "E. Europe Standard Time": "Europe/Bucharest", "UTC": "UTC", "Coordinated Universal Time": "UTC",
};
function zone(tz: string | undefined, fallback: string): string {
  if (!tz) return fallback;
  const t = tz.replace(/^\/+/, "").replace(/^"|"$/g, "");
  const z = WIN_TZ[t] || t;
  try { new Intl.DateTimeFormat("en-US", { timeZone: z }); return z; } catch { return fallback; }
}
function tzOffset(ms: number, tz: string): number {
  const p = Object.fromEntries(new Intl.DateTimeFormat("en-US", { timeZone: tz, hourCycle: "h23", year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit" })
    .formatToParts(new Date(ms)).filter((x) => x.type !== "literal").map((x) => [x.type, Number(x.value)]));
  return Date.UTC(p.year, p.month - 1, p.day, p.hour % 24, p.minute, p.second) - ms;
}
// Wall-clock time in a zone -> UTC ms (second pass settles DST edges).
export function wallToUtc(w: Wall, tz: string): number {
  const guess = Date.UTC(w.y, w.m - 1, w.d, w.h, w.mi, w.s);
  let t = guess - tzOffset(guess, tz);
  t = guess - tzOffset(t, tz);
  return t;
}

export function unfold(text: string): string[] {
  return text.replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n[ \t]/g, "").split("\n");
}
function parseLine(line: string): Prop | null {
  // NAME;PARAM=V;PARAM="V:x":VALUE - the first colon outside quotes ends the name/params.
  let q = false, i = 0;
  for (; i < line.length; i++) { const c = line[i]; if (c === '"') q = !q; else if (c === ":" && !q) break; }
  if (i >= line.length) return null;
  const [name, ...ps] = line.slice(0, i).split(";");
  const params: Record<string, string> = {};
  for (const p of ps) { const k = p.indexOf("="); if (k > 0) params[p.slice(0, k).toUpperCase()] = p.slice(k + 1).replace(/^"|"$/g, ""); }
  return { name: name.toUpperCase(), params, value: line.slice(i + 1) };
}
const unescape = (s: string) => s.replace(/\\n/gi, " ").replace(/\\([,;\\])/g, "$1").trim();

type When = { allDay: boolean; wall: Wall; utc: boolean; tz: string };
function parseWhen(p: Prop, fallbackTz: string): When | null {
  const v = p.value.trim(), m = v.match(/^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})?(Z)?)?$/);
  if (!m) return null;
  const allDay = p.params.VALUE === "DATE" || !m[4];
  return { allDay, utc: !!m[7], tz: m[7] ? "UTC" : zone(p.params.TZID, fallbackTz),
    wall: { y: +m[1], m: +m[2], d: +m[3], h: allDay ? 0 : +m[4], mi: allDay ? 0 : +m[5], s: allDay ? 0 : +(m[6] || 0) } };
}
const isoDate = (y: number, m: number, d: number) => `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
// An instance's identity: its date (all-day) or its UTC instant (timed), so an EXDATE written in UTC
// still matches a series written in a local zone.
const instKey = (wall: Wall, w: { allDay: boolean; utc: boolean; tz: string }, allDay = w.allDay) =>
  allDay ? isoDate(wall.y, wall.m, wall.d) : String(w.utc ? Date.UTC(wall.y, wall.m - 1, wall.d, wall.h, wall.mi, wall.s) : wallToUtc(wall, w.tz));
const keyOf = (w: Wall, allDay: boolean) => allDay ? isoDate(w.y, w.m, w.d) : `${isoDate(w.y, w.m, w.d)}T${w.h}:${w.mi}`;
function addDays(w: Wall, n: number): Wall { const d = new Date(Date.UTC(w.y, w.m - 1, w.d + n)); return { ...w, y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() }; }
const dow = (w: Wall) => new Date(Date.UTC(w.y, w.m - 1, w.d)).getUTCDay(); // 0 = Sunday
const DAYS: Record<string, number> = { SU: 0, MO: 1, TU: 2, WE: 3, TH: 4, FR: 5, SA: 6 };
const dim = (y: number, m: number) => new Date(Date.UTC(y, m, 0)).getUTCDate();
function durationMs(v: string): number | null {
  const m = v.match(/^([+-])?P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/); if (!m) return null;
  const ms = ((+(m[2] || 0) * 7 + +(m[3] || 0)) * 86400 + +(m[4] || 0) * 3600 + +(m[5] || 0) * 60 + +(m[6] || 0)) * 1000;
  return m[1] === "-" ? -ms : ms;
}

// Expands one rule into wall-clock starts (in the event's own zone), in order, capped.
export function expandRule(rrule: string, start: Wall, untilMs: (w: Wall) => boolean, cap = 2000): Wall[] | null {
  const r: Record<string, string> = Object.fromEntries(rrule.split(";").map((x) => x.split("=")).filter((x) => x.length === 2).map(([k, v]) => [k.toUpperCase(), v]));
  const freq = r.FREQ, iv = Math.max(1, parseInt(r.INTERVAL || "1", 10) || 1), count = r.COUNT ? parseInt(r.COUNT, 10) : Infinity;
  const out: Wall[] = []; let n = 0;
  const push = (w: Wall) => { if (n >= count || untilMs(w)) return false; out.push(w); n++; return out.length < cap; };
  if (freq === "DAILY" && !r.BYDAY) { for (let w = start; ; w = addDays(w, iv)) if (!push(w)) break; return out; }
  if (freq === "WEEKLY" || (freq === "DAILY" && r.BYDAY)) {
    const days = (r.BYDAY ? r.BYDAY.split(",").map((d) => DAYS[d.slice(-2)]).filter((d) => d != null) : [dow(start)]).sort((a, b) => a - b);
    const wkst = DAYS[r.WKST || "MO"] ?? 1, step = freq === "DAILY" ? 1 : iv;
    let weekStart = addDays(start, -((dow(start) - wkst + 7) % 7));
    for (let guard = 0; guard < 5000; guard++) {
      for (const d of days.slice().sort((a, b) => ((a - wkst + 7) % 7) - ((b - wkst + 7) % 7))) {
        const w = addDays(weekStart, (d - wkst + 7) % 7);
        if (keyOf(w, true) < keyOf(start, true)) continue;
        if (!push({ ...w, h: start.h, mi: start.mi, s: start.s })) return out;
      }
      weekStart = addDays(weekStart, 7 * step);
    }
    return out;
  }
  if (freq === "MONTHLY") {
    const by = r.BYDAY?.match(/^([+-]?\d)(SU|MO|TU|WE|TH|FR|SA)$/);
    if (r.BYDAY && !by) return null;
    for (let i = 0, y = start.y, m = start.m; i < 5000; i++) {
      let day: number | null = null;
      if (by) {
        const nth = +by[1], wd = DAYS[by[2]], last = dim(y, m);
        if (nth > 0) { const first = dow({ ...start, y, m, d: 1 }); day = 1 + ((wd - first + 7) % 7) + (nth - 1) * 7; }
        else { const ld = dow({ ...start, y, m, d: last }); day = last - ((ld - wd + 7) % 7) + (nth + 1) * 7; }
        if (day < 1 || day > last) day = null;
      } else day = start.d <= dim(y, m) ? start.d : null;
      if (day != null) { const w = { ...start, y, m, d: day }; if (keyOf(w, false) >= keyOf(start, false) && !push(w)) return out; }
      m += iv; while (m > 12) { m -= 12; y++; }
    }
    return out;
  }
  if (freq === "YEARLY" && !r.BYDAY) {
    for (let y = start.y, i = 0; i < 300; y += iv, i++) { if (start.d <= dim(y, start.m)) { if (!push({ ...start, y })) break; } }
    return out;
  }
  return null; // unsupported shape: caller shows the first occurrence only
}

// Parse a whole calendar and return what falls in [fromMs, toMs).
export function readIcs(text: string, fromMs: number, toMs: number, fallbackTz: string, max = 3000): ExtEvent[] {
  const lines = unfold(text);
  if (!lines.some((l) => l.trim().toUpperCase() === "BEGIN:VCALENDAR")) throw new Error("that link didn’t return a calendar");
  const evs: Prop[][] = []; let cur: Prop[] | null = null, depth = 0;
  for (const l of lines) {
    const u = l.trim().toUpperCase();
    if (u === "BEGIN:VEVENT") { cur = []; depth = 0; continue; }
    if (!cur) continue;
    if (u.startsWith("BEGIN:")) { depth++; continue; }
    if (u.startsWith("END:") && depth > 0) { depth--; continue; }
    if (u === "END:VEVENT") { evs.push(cur); cur = null; continue; }
    if (depth === 0) { const p = parseLine(l); if (p) cur.push(p); }
  }
  // Moved / cancelled single instances: RECURRENCE-ID rows replace that instance of their series.
  const moved = new Map<string, Set<string>>();
  for (const e of evs) {
    const uid = e.find((p) => p.name === "UID")?.value, rid = e.find((p) => p.name === "RECURRENCE-ID");
    if (uid && rid) { const w = parseWhen(rid, fallbackTz); if (w) { if (!moved.has(uid)) moved.set(uid, new Set()); moved.get(uid)!.add(instKey(w.wall, w)); } }
  }
  const out: ExtEvent[] = [];
  const emit = (startW: Wall, w: When, durMs: number, title: string) => {
    if (w.allDay) {
      const s = isoDate(startW.y, startW.m, startW.d), days = Math.max(1, Math.round(durMs / 86400000)), e = addDays(startW, days);
      const sMs = Date.UTC(startW.y, startW.m - 1, startW.d), eMs = Date.UTC(e.y, e.m - 1, e.d);
      if (eMs > fromMs - 86400000 && sMs < toMs + 86400000) out.push({ start: s, end: isoDate(e.y, e.m, e.d), allDay: true, title });
    } else {
      const s = w.utc ? Date.UTC(startW.y, startW.m - 1, startW.d, startW.h, startW.mi, startW.s) : wallToUtc(startW, w.tz);
      if (s + durMs > fromMs && s < toMs) out.push({ start: new Date(s).toISOString(), end: durMs > 0 ? new Date(s + durMs).toISOString() : null, allDay: false, title });
    }
  };
  for (const e of evs) {
    if (out.length >= max) break;
    const get = (n: string) => e.find((p) => p.name === n);
    if ((get("STATUS")?.value || "").toUpperCase() === "CANCELLED") continue;
    const ds = get("DTSTART"); if (!ds) continue;
    const w = parseWhen(ds, fallbackTz); if (!w) continue;
    const de = get("DTEND"), du = get("DURATION");
    let durMs = w.allDay ? 86400000 : 0;
    if (de) { const x = parseWhen(de, fallbackTz); if (x) {
      durMs = w.allDay ? Date.UTC(x.wall.y, x.wall.m - 1, x.wall.d) - Date.UTC(w.wall.y, w.wall.m - 1, w.wall.d)
        : (x.utc ? Date.UTC(x.wall.y, x.wall.m - 1, x.wall.d, x.wall.h, x.wall.mi, x.wall.s) : wallToUtc(x.wall, x.tz)) - (w.utc ? Date.UTC(w.wall.y, w.wall.m - 1, w.wall.d, w.wall.h, w.wall.mi, w.wall.s) : wallToUtc(w.wall, w.tz)); } }
    else if (du) durMs = durationMs(du.value.trim()) ?? durMs;
    const title = unescape(get("SUMMARY")?.value || "Busy") || "Busy";
    const rr = get("RRULE"), uid = get("UID")?.value || "";
    if (!rr || get("RECURRENCE-ID")) { emit(w.wall, w, durMs, title); continue; }
    const ex = new Set<string>(moved.get(uid) || []);
    for (const p of e.filter((x) => x.name === "EXDATE")) for (const v of p.value.split(",")) { const x = parseWhen({ ...p, value: v }, fallbackTz); if (x) ex.add(instKey(x.wall, x, w.allDay)); }
    const um = rr.value.match(/UNTIL=([0-9TZ]+)/i), until = um ? parseWhen({ name: "UNTIL", params: {}, value: um[1] }, w.tz) : null;
    const untilKey = until ? keyOf(until.wall, w.allDay) : null;
    // Past the window's end there is nothing more to show; UNTIL ends the series.
    const stop = (x: Wall) => (untilKey != null && keyOf(x, w.allDay) > untilKey) || Date.UTC(x.y, x.m - 1, x.d) > toMs + 86400000;
    const starts = expandRule(rr.value, w.wall, stop);
    if (!starts) { emit(w.wall, w, durMs, title); continue; }
    for (const s of starts) { if (out.length >= max) break; if (!ex.has(instKey(s, w))) emit(s, w, durMs, title); }
  }
  return out.sort((a, b) => a.start.localeCompare(b.start));
}
