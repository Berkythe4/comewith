// The rules of the nightly refresh, apart from the I/O, so they can be tested (steps.test.ts).
export const STEPS = ["ra", "tm", "dice", "dice2", "match", "scan"] as const;
export type Step = typeof STEPS[number];
export const FEEDS: string[] = ["ra", "tm", "dice", "dice2"];
export const LABEL: Record<string, string> = {
  ra: "Resident Advisor", tm: "Ticketmaster", dice: "DICE (next 6 weeks)", dice2: "DICE (weeks 7 to 12)",
  match: "SoundCloud links", scan: "Song reading",
};
export const nextStep = (s: string): string => STEPS[STEPS.indexOf(s as Step) + 1] ?? "done";

const nyDay = (d: Date) => d.toLocaleDateString("en-CA", { timeZone: "America/New_York" });
export const dayPlus = (iso: string, n: number) => new Date(Date.parse(iso + "T12:00:00Z") + n * 864e5).toISOString().slice(0, 10);

/** Function and body for one feed. DICE is split: its detail budget is spent soonest-first and the runtime stops at ~150 s. */
export function feedCall(step: string, now = new Date()): { fn: string; body: Record<string, unknown> } {
  const today = nyDay(now);
  if (step === "ra") return { fn: "pull-ra-market", body: { area: 8, days: 90 } };
  if (step === "tm") return { fn: "pull-ticketmaster", body: { days: 90 } };
  const from = step === "dice" ? today : dayPlus(today, 43);
  return { fn: "pull-dice", body: { from, to: dayPlus(from, step === "dice" ? 42 : 41), maxDetail: 900 } };
}

/** Everything a feed's reply says went missing, in words. Empty = it came back whole. */
export function feedProblems(step: string, d: any): string[] {
  const out: string[] = [], n = LABEL[step];
  if (!d || d.success === false) return [`${n}: no usable answer`];
  if (d.truncated) out.push(`${n}: more listings than we could page through`);
  if (d.prune_skipped) out.push(`${n}: ${d.prune_skipped}`);
  if (d.search_failed?.length) out.push(`${n}: lost ${d.search_failed.length} searches (${d.search_failed.slice(0, 4).join(", ")})`);
  const capped = Array.isArray(d.search_capped) ? d.search_capped.length : Number(d.search_capped) || 0;
  if (capped) out.push(`${n}: ${capped} searches had more pages than we read`);
  if (d.dropped_over_cap) out.push(`${n}: ${d.dropped_over_cap} shows over the limit`);
  if (d.not_reached) out.push(`${n}: ran out of time before ${d.not_reached} shows`);
  if (d.details_missing) out.push(`${n}: ${d.details_missing} shows came back without details`);
  if (d.artist_error) out.push(`${n}: the artists did not save`);
  return out;
}
export const savedOf = (d: any): number => Number(d?.events_saved ?? d?.edm_saved ?? d?.saved ?? 0);

/** failed = a listings source never came through; partial = something is missing; ok = nothing is. */
export const finalStatus = (gaveUp: string[], problems: string[]) =>
  gaveUp.some((s) => FEEDS.includes(s)) ? "failed" : problems.length ? "partial" : "ok";
