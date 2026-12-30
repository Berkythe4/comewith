// SoundCloud links as Resident Advisor sends them, turned into a PROFILE link or nothing.
//
// RA stores whatever an artist pasted, minus the host. So "https://on.soundcloud.com/<code>"
// (the app's Share button) arrives as "https://www.soundcloud.com/<code>", which 404s: on
// 2026-12-30 that hid about 20 upcoming artists whose profiles were perfectly alive.
// Pure functions + an injected fetch, so sclink.test.ts can run them with no network.

const RESERVED = new Set(["tracks", "discover", "search", "you", "sets", "stream", "upload", "pages", "feed", "home", "charts", "signin", "login", "settings", "people", "popular", "http:", "https:"]);

/** The profile part of a soundcloud.com link, original case kept (share codes need it). */
export function scSlug(url: string | null | undefined): string | null {
  const m = /^(?:https?:\/\/)?(?:www\.|m\.|on\.)?soundcloud\.com\/+([^?#]*)/i.exec((url || "").trim());
  if (!m) return null;
  const first = m[1].split("/").filter(Boolean)[0] || "";
  if (!first || RESERVED.has(first.toLowerCase()) || !/^[A-Za-z0-9_-]+$/.test(first)) return null;
  return first;
}

/** Share codes are 15-20 mixed-case letters and digits; profile addresses are lower case. */
export const isShareCode = (slug: string | null): boolean =>
  !!slug && /^[A-Za-z0-9]{15,20}$/.test(slug) && /[A-Z]/.test(slug) && /[a-z]/.test(slug) && /\d/.test(slug);

export const profileUrl = (slug: string) => `https://soundcloud.com/${slug}`;

/** Where a share code leads, ONLY when that is a profile. A share of a track or a set names
 *  whoever uploaded it, often a venue or a label, so it is not evidence of the artist. */
export function profileFromRedirect(location: string | null): string | null {
  const m = /^https?:\/\/(?:www\.|m\.)?soundcloud\.com\/([^?#]*)/i.exec(location || "");
  if (!m) return null;
  const parts = m[1].split("/").filter(Boolean);
  if (parts.length !== 1) return null;
  const slug = scSlug(profileUrl(parts[0]));
  return slug ? profileUrl(slug) : null;
}

type Fetch = (url: string, init?: RequestInit) => Promise<Response>;

export async function resolveShareCode(code: string, f: Fetch): Promise<string | null> {
  try {
    const r = await f(`https://on.soundcloud.com/${code}`, { redirect: "manual", signal: AbortSignal.timeout(6000) });
    await r.body?.cancel();
    return profileFromRedirect(r.headers.get("location"));
  } catch { return null; }
}

/** True only on a definite 404. A timeout or a block is NOT proof the profile is gone. */
export async function isGone(url: string, f: Fetch): Promise<boolean> {
  try {
    const r = await f(url, { signal: AbortSignal.timeout(6000) });
    await r.body?.cancel();
    return r.status === 404;
  } catch { return false; }
}

/** Run `job` over `items`, `n` at a time. */
export async function pool<T>(items: T[], n: number, job: (x: T) => Promise<void>): Promise<void> {
  let i = 0;
  await Promise.all(Array.from({ length: Math.min(n, items.length) }, async () => { while (i < items.length) await job(items[i++]); }));
}
