// Which Beatport release is this song? Pure functions, tested in cart.test.ts.
//
// The hard case is a remix. SoundCloud credits the UPLOADER ("Klangkarussell") and puts
// everybody else in the title ("Sing To The Moon - Laura Mvula (Klangkarussell Remix)").
// Beatport credits Laura Mvula, lists Klangkarussell as remixer, and titles it "Sing to
// the Moon". So names are taken OUT of the title before titles are compared, and a match
// always needs the artist too: a title alone ("Talking") matches a stranger's song.
import { isRemix, norm, remixTag, searchTerms, sim } from "./match.ts";

const quiet = (s: string) => String(s || "").replace(/[\u2018\u2019'`\u00b4]/g, "").replace(/\((?:preview|snippet|clip)\)/gi, " ");
const REMIX_GROUP = /[([][^)\]]*\b(?:remix|rmx|edit|bootleg|flip|refix|vip|rework)\b[^)\]]*[)\]]/gi;
const STD = /\((?:original|extended|radio|club|vocal|instrumental|album|single)\s*(?:mix|edit|version|cut)?\)/gi;
const core = (s: string) => norm(quiet(s).replace(STD, " ").replace(REMIX_GROUP, " "));

// "Claude VonStroke" also finds "claude von stroke": spaces inside a name are optional.
function nameRe(name: string): RegExp | null {
  const letters = norm(quiet(name)).replace(/ /g, "");
  if (letters.length < 3) return null;
  return new RegExp("\\b" + letters.split("").join(" ?") + "\\b", "g");
}
function withoutNames(title: string, names: string[]): string {
  let t = title;
  for (const n of names) { const re = nameRe(n); if (re) t = t.replace(re, " "); }
  t = t.replace(/\s+/g, " ").trim();
  let prev = "";
  while (prev !== t) { prev = t; t = t.replace(/^(?:and|x|vs|by|with)\s+|\s+(?:and|x|vs|by|with)$/g, "").trim(); }
  return t || title;
}

const names = (l: any) => (Array.isArray(l) ? l : []).map((a: any) => String(a?.name || "")).filter(Boolean);
const ODD = /\b(?:radio|short|instrumental|dub|acapella|a cappella|vocal|mixed|sped|slowed)\b/i;

export function candTitle(c: any): string {
  const mix = String(c?.mix_name || "");
  return [c?.name, mix && !/^original( mix)?$/i.test(mix) ? `(${mix})` : ""].filter(Boolean).join(" ");
}

export function beatportScore(title: string, artist: string, c: any): number {
  const cTitle = candTitle(c);
  const by = names(c?.artists), rmx = names(c?.remixers), all = [...by, ...rmx];
  if (isRemix(title) !== isRemix(cTitle)) return 0;
  const rA = remixTag(quiet(title)), rB = remixTag(quiet(cTitle));
  if (rA && rB && sim(rA, rB) < 0.6) return 0;

  const want = core(title), have = core(cTitle);
  // Compared on the SONG only. With "(X Remix)" left in, any two remixes by X look alike.
  let tScore = Math.max(sim(want, have), sim(withoutNames(want, all), have));
  // "El Ritmo - The Rhythm" is sold as "El Ritmo": one whole part of the title is the
  // release. Worth showing, never sure enough to tick by itself.
  const parts = String(title).replace(REMIX_GROUP, " ").split(/\s+[-\u2013\u2014]\s+|['"\u2018\u2019\u201c\u201d]/).map((x) => withoutNames(core(x), all));
  if (have.length >= 5 && parts.includes(have)) tScore = Math.max(tScore, 0.75);
  // Two of three words is a different song: "Your Body" / "Control Your Body",
  // "Shake n Bounce" / "Pop n Shake" (Ep12, 2026-12-31).
  if (tScore < 0.68) return 0;

  const inTitle = by.some((n) => { const re = nameRe(n); return !!re && re.test(norm(quiet(title))); });
  const aScore = inTitle ? 1 : Math.max(0, sim(artist, by.join(" ")), ...all.map((n) => sim(artist, n)));
  if (aScore < 0.34) return 0;
  return 0.68 * tScore + 0.32 * aScore;
}

// Same song, several files: take the DJ version. Extended, then original, then the rest,
// and an edit nobody asked for last (and flagged, so it is never ticked by itself).
const oddMix = (title: string, c: any) => ODD.test(String(c?.mix_name || "")) && !ODD.test(title);
function mixRank(title: string, c: any): number {
  const m = String(c?.mix_name || "");
  if (oddMix(title, c)) return 0;
  return /extended/i.test(m) ? 3 : /original/i.test(m) || !m ? 2 : 1;
}

export function pickBeatport(title: string, artist: string, cands: any[]): { best: any; score: number } {
  const scored = (cands || []).map((c) => ({ c, s: beatportScore(title, artist, c), r: mixRank(title, c) })).filter((x) => x.s >= 0.62);
  if (!scored.length) return { best: null, score: 0 };
  // The version only decides between equally good matches.
  const top = Math.max(...scored.map((x) => x.s));
  const { c, s } = scored.filter((x) => x.s >= top - 0.03).sort((a, b) => b.r - a.r || b.s - a.s)[0];
  return { best: { ...c, _title: candTitle(c), _artist: names(c.artists).join(", "), _oddMix: oddMix(title, c) }, score: s };
}

// What to type into Beatport's search box, most likely to work first.
export function storeQueries(title: string, artist: string): string[] {
  const q = searchTerms(title, artist);
  const out = [`${q.artist} ${q.title}`.trim(), norm(quiet(q.title)), `${core(q.title)} ${remixTag(q.title)}`.trim(), core(q.title)];
  return [...new Set(out.filter(Boolean))];
}
