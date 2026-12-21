// node --test supabase/functions/dj-ext-calendar/ics.test.ts
import { test } from "node:test";
import assert from "node:assert/strict";
import { readIcs, wallToUtc } from "./ics.ts";

const cal = (...ev: string[]) => ["BEGIN:VCALENDAR", "VERSION:2.0", ...ev.flatMap((e) => ["BEGIN:VEVENT", ...e.split("\n"), "END:VEVENT"]), "END:VCALENDAR"].join("\r\n");
const W = (a: string, b: string) => [Date.parse(a), Date.parse(b)] as const;

test("zone conversion handles DST", () => {
  assert.equal(new Date(wallToUtc({ y: 2026, m: 12, d: 22, h: 19, mi: 0, s: 0 }, "America/New_York")).toISOString(), "2026-12-23T00:00:00.000Z");
  assert.equal(new Date(wallToUtc({ y: 2026, m: 7, d: 1, h: 19, mi: 0, s: 0 }, "America/New_York")).toISOString(), "2026-07-01T23:00:00.000Z");
});

test("timed, all-day, folded summary, cancelled skipped", () => {
  const t = cal("UID:a\nDTSTART;TZID=America/New_York:20261222T190000\nDTEND;TZID=America/New_York:20261222T210000\nSUMMARY:Dinner with\n  Sam\\, Jo",
    "UID:b\nDTSTART;VALUE=DATE:20261224\nDTEND;VALUE=DATE:20261226\nSUMMARY:Holiday",
    "UID:c\nDTSTART:20261223T150000Z\nSTATUS:CANCELLED\nSUMMARY:Gone");
  const ev = readIcs(t, ...W("2026-12-01", "2027-01-01"), "America/New_York");
  assert.deepEqual(ev.map((e) => [e.title, e.start, e.end, e.allDay]), [
    ["Dinner with Sam, Jo", "2026-12-23T00:00:00.000Z", "2026-12-23T02:00:00.000Z", false],
    ["Holiday", "2026-12-24", "2026-12-26", true]]);
});

test("weekly BYDAY with EXDATE (written in UTC) and a moved instance", () => {
  const t = cal("UID:w\nDTSTART;TZID=America/New_York:20261201T180000\nDURATION:PT1H\nRRULE:FREQ=WEEKLY;BYDAY=TU,TH;COUNT=6\nEXDATE:20261203T230000Z\nSUMMARY:Gym",
    "UID:w\nRECURRENCE-ID;TZID=America/New_York:20261208T180000\nDTSTART;TZID=America/New_York:20261208T200000\nDURATION:PT1H\nSUMMARY:Gym (late)");
  const ev = readIcs(t, ...W("2026-11-01", "2027-02-01"), "America/New_York");
  assert.deepEqual(ev.map((e) => e.start.slice(0, 16) + " " + e.title), [
    "2026-12-01T23:00 Gym", "2026-12-09T01:00 Gym (late)", "2026-12-10T23:00 Gym", "2026-12-15T23:00 Gym", "2026-12-17T23:00 Gym"]);
});

test("monthly nth weekday, UNTIL, window clipping, daily interval", () => {
  const t = cal("UID:m\nDTSTART;TZID=America/New_York:20260105T120000\nDTEND;TZID=America/New_York:20260105T130000\nRRULE:FREQ=MONTHLY;BYDAY=-1FR;UNTIL=20260501T000000Z\nSUMMARY:Last Friday",
    "UID:d\nDTSTART;VALUE=DATE:20260301\nRRULE:FREQ=DAILY;INTERVAL=10\nSUMMARY:Every 10 days");
  const ev = readIcs(t, ...W("2026-02-01", "2026-04-01"), "America/New_York");
  assert.deepEqual(ev.filter((e) => e.title === "Last Friday").map((e) => e.start.slice(0, 10)), ["2026-02-27", "2026-03-27"]);
  assert.deepEqual(ev.filter((e) => !e.title.startsWith("Last")).map((e) => e.start), ["2026-03-01", "2026-03-11", "2026-03-21", "2026-03-31"]);
});

test("not a calendar is an error, not an empty calendar", () => {
  assert.throws(() => readIcs("<html>login</html>", 0, 1, "UTC"), /didn’t return a calendar/);
});
