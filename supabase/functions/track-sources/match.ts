// ---- matching (mirrors the dashboard's Rekordbox matcher) --------------------
// Combining-mark range via the constructor — a literal U+0300–U+036F class is
// invisible in source and gets mangled by editors/encodings.
const DIACRITICS = new RegExp("[\\u0300-\\u036f]", "g");
export const norm = (s: string) =>
  String(s || "").toLowerCase().normalize("NFD").replace(DIACRITICS, "")
    .replace(/&/g, " and ")
    .replace(/\((?:original|extended|radio|club|dub|vocal|instrumental)\s*(?:mix|edit|version|cut)?\)/g, " ")
    .replace(/\[[^\]]*\]/g, " ")
    .replace(/\b(?:feat|ft|featuring)\b.*$/, " ")
    .replace(/[^a-z0-9]+/g, " ").trim();

export function sim(a: string, b: string): number {
  const x = norm(a), y = norm(b);
  if (!x || !y) return 0;
  if (x === y) return 1;
  // Containment must be LENGTH-AWARE. A flat 0.92 meant "If U Need It" scored
  // 0.92 against "Sammy Virji: If U Need It (Callto Speed Garage Dub)" purely
  // because the words appear inside it — so a bootleg dub outscored the real
  // release. The more extra material the container carries, the less it means.
  if (x.includes(y) || y.includes(x)) {
    const ratio = Math.min(x.length, y.length) / Math.max(x.length, y.length);
    return 0.92 * ratio;
  }
  const A = new Set(x.split(" ")), B = new Set(y.split(" "));
  let inter = 0;
  for (const t of A) if (B.has(t)) inter++;
  return (2 * inter) / (A.size + B.size);
}
// A remix is a DIFFERENT SONG: if either side names a remix/edit, both must agree
// on the remixer, otherwise the original mix would happily match "(X Remix)".
// "(Radio Edit)" / "(Extended Mix)" describe the ORIGINAL release, so strip those
// standard qualifiers before looking for a remixer — otherwise every radio edit
// gets treated as somebody's remix and never matches its own release.
const STD_QUALIFIER = /\((?:original|extended|radio|club|vocal|instrumental|album|single)\s*(?:mix|edit|version|cut)?\)/gi;
export function remixTag(s: string): string {
  const cleaned = String(s || "").replace(STD_QUALIFIER, " ");
  const m = cleaned.match(/[([]([^)\]]*\b(?:remix|rmx|edit|bootleg|flip|refix|vip|rework)\b[^)\]]*)[)\]]/i);
  return m ? norm(m[1]) : "";
}
// Bracket-only detection isn't enough: uploaders write "Sammy Virji. If U Need
// It. Pat Lok Flip." with no brackets at all, which sailed past the guard and
// matched the ORIGINAL — i.e. it would send you to buy the wrong track. So also
// look for the giveaway word anywhere in the string. "edit"/"vip" stay
// bracket-only because "Radio Edit" is a normal thing to call an original.
const REMIX_ANY = /\b(?:remix|rmx|bootleg|flip|refix|mashup)\b/i;
export const isRemix = (s: string) => REMIX_ANY.test(String(s || "")) || remixTag(s) !== "";
export function score(title: string, artist: string, candTitle: string, candArtist: string): number {
  // One is a remix and the other isn't → different songs, full stop.
  if (isRemix(title) !== isRemix(candTitle)) return 0;
  const rA = remixTag(title), rB = remixTag(candTitle);
  if (rA && rB && sim(rA, rB) < 0.6) return 0;
  return 0.68 * sim(title, candTitle) + 0.32 * sim(artist, candArtist);
}
export const MIN_SCORE = 0.62;

// SoundCloud upload titles are messy in ways that wreck a store search: promo
// junk ("[Free Download]", "(Beatport link in bio)"), and the artist name
// repeated INSIDE the title ("Deeper Purpose - Cigarettes" by Deeper Purpose).
// Searching those verbatim is why a track that IS in the store comes back empty.
export function searchTerms(title: string, artist: string) {
  let t = String(title || "")
    .replace(/\[[^\]]*\]/g, " ")
    .replace(/\([^)]*\b(?:free|download|out now|link in bio|premiere|forthcoming|buy now|support)\b[^)]*\)/gi, " ")
    .replace(/\b(?:free\s*d\/?l|free\s*download|out\s*now|premiere)\b/gi, " ");
  const cleanArtist = String(artist || "").replace(/^[\s"'“”‘’]+|[\s"'“”‘’]+$/g, "").trim();
  const a = norm(cleanArtist);
  if (a) {
    const parts = t.split(/\s+[-–—]\s+/);
    if (parts.length >= 2 && norm(parts[0]) === a) t = parts.slice(1).join(" - ");
  }
  t = t.replace(/\s{2,}/g, " ").trim();
  return { title: t || String(title || ""), artist: cleanArtist };
}
