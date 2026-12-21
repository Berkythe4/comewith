// The episode's calendar item at Go live.
//
//   node --test supabase/functions/sc-connect/radio_post.test.ts
//
// Since 289 the rule lives ONCE, in SQL: public.social_release_card(station,
// url, caption). Both Go live paths call it - the scheduled one from
// radio_publish_station(), the manual one (sc-connect finalize) via rpc with the
// arguments built here. It folds the episode into the planned IG release item
// (platform both: YouTube/SC = Keith, Instagram = Janelle) instead of adding a
// second card, and creates the co-owned item only when none is planned.

export type ReleaseStation = { id: string; station_no: number | null; name: string | null };

export function radioReleaseArgs(pl: ReleaseStation, descSc: string | null, pageUrl: string) {
  return { p_station: pl.id, p_url: pageUrl, p_caption: (descSc || "").slice(0, 1000) };
}
