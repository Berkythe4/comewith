// Pure rules for an equipment rental: what is picked, how many days, what it costs. No I/O.
// Prices always come from the catalog the DATABASE returned, never from the browser.

export type Item = { key: string; label: string; detail: string | null; rate: number; pool: string; units: number };
export type Line = { key: string; label: string; detail: string | null; rate: number };
export class Bad extends Error {}

const LOCAL = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})$/;
const cents = (n: number) => Math.round(n * 100) / 100;

/** "2027-01-08T18:00" as a clock reading, ignoring time zones. */
export function wall(s: unknown): number {
  const m = LOCAL.exec(String(s ?? ""));
  if (!m) throw new Bad("Please pick a pickup and return date and time.");
  const t = Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]);
  if (new Date(t).toISOString().slice(0, 16) !== s) throw new Bad("That date does not exist.");
  return t;
}

/** The same clock reading in Brooklyn, as a real instant. */
export function nyToUtc(local: string): string {
  const w = wall(local);
  const offset = (at: number) => {
    const p = Object.fromEntries(new Intl.DateTimeFormat("en-US", {
      timeZone: "America/New_York", hourCycle: "h23", year: "numeric", month: "numeric", day: "numeric", hour: "numeric", minute: "numeric",
    }).formatToParts(new Date(at)).map((x) => [x.type, +x.value]));
    return Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute) - at;
  };
  const first = w - offset(w);
  return new Date(w - offset(first)).toISOString();
}

/** A rental day is 24 hours on the clock; part of a day counts as a day. (Clock time, so the November change never adds one.) */
export function rentalDays(pickup: string, ret: string): number {
  const h = (wall(ret) - wall(pickup)) / 36e5;
  if (h <= 0) throw new Bad("The return has to be after the pickup.");
  const d = Math.ceil(h / 24);
  if (d > 60) throw new Bad("For rentals over 60 days, please email us.");
  return d;
}

/** Each thing once; a pair plus a single IS all three, at the bundle rate. */
export function pickItems(keys: unknown, catalog: Item[]): Line[] {
  if (!Array.isArray(keys) || !keys.length) throw new Bad("Please pick at least one item.");
  let k = [...new Set(keys.map(String))];
  if (k.includes("cdj_pair") && k.includes("cdj_single") && !k.includes("cdj_trio")) {
    k = k.filter((x) => x !== "cdj_pair" && x !== "cdj_single").concat("cdj_trio");
  }
  for (const x of k) if (!catalog.some((c) => c.key === x)) throw new Bad("One of those items is not available to rent.");
  return catalog.filter((c) => k.includes(c.key)).map(({ key, label, detail, rate }) => ({ key, label, detail, rate: Number(rate) }));
}

export function amount(v: unknown, what: string): number {
  if (v == null || v === "") return 0;
  const n = Number(v);
  if (!Number.isFinite(n) || n < 0 || n > 100000) throw new Bad(`${what} has to be a dollar amount.`);
  return cents(n);
}

export function price(lines: Line[], days: number, delivery = 0, discount = 0) {
  const perDay = cents(lines.reduce((t, l) => t + l.rate, 0));
  const subtotal = cents(perDay * days);
  if (discount > subtotal) throw new Bad("The discount is more than the rental.");
  return { days, per_day: perDay, subtotal, delivery_fee: delivery, discount, total: cents(subtotal - discount + delivery), late_fee: perDay };
}
