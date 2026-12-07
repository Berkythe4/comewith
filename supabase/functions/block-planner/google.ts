// block-planner / google.ts — Google Calendar API, server side only.
//
// Auth: a Google service account (secret GOOGLE_SA_JSON = the key file, raw
// JSON or base64). Optional GOOGLE_SA_SUBJECT = berky@comewith.org turns on
// domain-wide delegation (the service account acts AS Keith and sees his
// calendars with no per-calendar sharing). Without GOOGLE_SA_JSON every call
// throws NotConfigured, which the function reports as a documented no-op.
//
// Every write goes through patchDescription(): allowlist first, then a body of
// { description } only, sent to the INSTANCE id (never the series), with
// sendUpdates=none. Nothing in this file can add a reminder.

import { assertInsertBody, assertWritableFor, isAllowedFor, patchBody, PlannerRefusal, type GEvent, type WriteScope } from "./core.ts";

export class NotConfigured extends Error {}

const API = "https://www.googleapis.com/calendar/v3";
const SCOPE = "https://www.googleapis.com/auth/calendar.events";

type FetchFn = typeof fetch;
let fetchImpl: FetchFn = (...a) => fetch(...a);
export function _setFetch(f: FetchFn) { fetchImpl = f; } // tests only
let envImpl: (k: string) => string | undefined = (k) => (globalThis as any).Deno?.env.get(k);
export function _setEnv(f: (k: string) => string | undefined) { envImpl = f; cached = null; } // tests only

let cached: { token: string; exp: number } | null = null;

// Two ways in (260): a service-account key (GOOGLE_SA_JSON), or Keith's own
// sign-in - an Internal OAuth client (GOOGLE_OAUTH_CLIENT_ID/SECRET) plus the
// refresh token block-planner-oauth stored in vault. index.ts loads that token
// per request via setOAuthRefreshToken(). The key wins if both exist.
let oauthRefresh: string | null = null;
export function setOAuthRefreshToken(t: string | null) { if (t !== oauthRefresh) cached = null; oauthRefresh = t || null; }

// Whose Google this is (264). Every read and write is checked against the
// account in use: Keith's four calendars for him, the person's own main
// calendar for anyone else. A service-account key (if one is ever set) only
// ever acts for Keith. The default is Keith, which is what 258-260 assumed.
let scope: WriteScope | null = { isSiteOwner: true, email: "" };
let allowServiceAccount = true;
export function useAccount(a: { refreshToken: string | null; scope: WriteScope; allowServiceAccount: boolean }) {
  setOAuthRefreshToken(a.refreshToken);
  if (a.allowServiceAccount !== allowServiceAccount || a.scope.email !== scope?.email || a.scope.isSiteOwner !== scope?.isSiteOwner) cached = null;
  scope = a.scope; allowServiceAccount = a.allowServiceAccount;
}
export const allowed = (calendarId: unknown) => isAllowedFor(calendarId, scope);
export function mode(): "service_account" | "oauth" | null {
  if (envImpl("GOOGLE_SA_JSON") && allowServiceAccount) return "service_account";
  if (envImpl("GOOGLE_OAUTH_CLIENT_ID") && envImpl("GOOGLE_OAUTH_CLIENT_SECRET") && oauthRefresh) return "oauth";
  return null;
}
export function oauthClientReady(): boolean { return !!(envImpl("GOOGLE_OAUTH_CLIENT_ID") && envImpl("GOOGLE_OAUTH_CLIENT_SECRET")); }
export function configured(): boolean { return mode() !== null; }

function b64url(bytes: Uint8Array | string): string {
  const bin = typeof bytes === "string" ? bytes : String.fromCharCode(...bytes);
  return btoa(bin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}
function pemToDer(pem: string): Uint8Array {
  const b = pem.replace(/-----[^-]+-----/g, "").replace(/\s+/g, "");
  return Uint8Array.from(atob(b), (c) => c.charCodeAt(0));
}

async function accessToken(): Promise<string> {
  const now = Math.floor(Date.now() / 1000);
  if (cached && cached.exp - 60 > now) return cached.token;
  if (mode() === "oauth") {
    const r = await fetchImpl("https://oauth2.googleapis.com/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        grant_type: "refresh_token", refresh_token: oauthRefresh!,
        client_id: envImpl("GOOGLE_OAUTH_CLIENT_ID")!, client_secret: envImpl("GOOGLE_OAUTH_CLIENT_SECRET")!,
      }),
      signal: AbortSignal.timeout(15000),
    });
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.access_token) {
      if (j.error === "invalid_grant") throw new Error("Google sign-in was revoked or expired (invalid_grant) - press Connect Google in the planner again");
      throw new Error(`Google token refused: ${j.error || r.status} ${j.error_description || ""}`.trim());
    }
    cached = { token: j.access_token, exp: now + (j.expires_in || 3600) };
    return cached.token;
  }
  const raw = envImpl("GOOGLE_SA_JSON");
  if (!raw) throw new NotConfigured("Google Calendar is not connected");
  let sa: { client_email: string; private_key: string };
  try { sa = JSON.parse(raw.trim().startsWith("{") ? raw : atob(raw.trim())); }
  catch { throw new Error("GOOGLE_SA_JSON is not a service-account key (JSON or base64 JSON)"); }
  const sub = envImpl("GOOGLE_SA_SUBJECT");
  const header = b64url(JSON.stringify({ alg: "RS256", typ: "JWT" }));
  const claim = b64url(JSON.stringify({
    iss: sa.client_email, scope: SCOPE, aud: "https://oauth2.googleapis.com/token",
    iat: now, exp: now + 3600, ...(sub ? { sub } : {}),
  }));
  const key = await crypto.subtle.importKey("pkcs8", pemToDer(sa.private_key),
    { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" }, false, ["sign"]);
  const sig = new Uint8Array(await crypto.subtle.sign("RSASSA-PKCS1-v1_5", key, new TextEncoder().encode(`${header}.${claim}`)));
  const r = await fetchImpl("https://oauth2.googleapis.com/token", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer", assertion: `${header}.${claim}.${b64url(sig)}` }),
    signal: AbortSignal.timeout(15000),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok || !j.access_token) throw new Error(`Google token refused: ${j.error || r.status} ${j.error_description || ""}`.trim());
  cached = { token: j.access_token, exp: now + (j.expires_in || 3600) };
  return cached.token;
}

async function gfetch(path: string, init: RequestInit = {}): Promise<Response> {
  const tok = await accessToken();
  return fetchImpl(API + path, {
    ...init,
    headers: { ...(init.headers || {}), Authorization: `Bearer ${tok}`, "Content-Type": "application/json" },
    signal: AbortSignal.timeout(20000),
  });
}

// Every instance in the window, cancelled ones included (showDeleted), paged to
// the end. `complete` is false if any page failed: a partial read must never
// be used to decide that something was deleted (CLAUDE.md §92 prune rule).
export async function listInstances(calendarId: string, timeMin: string, timeMax: string):
  Promise<{ items: GEvent[]; complete: boolean; error?: string }> {
  if (!allowed(calendarId)) throw new PlannerRefusal("calendar_not_allowed", `Refused to read ${calendarId}`);
  const items: GEvent[] = [];
  let pageToken = "";
  for (let page = 0; page < 20; page++) {
    const q = new URLSearchParams({ singleEvents: "true", showDeleted: "true", timeMin, timeMax, maxResults: "2500" });
    if (pageToken) q.set("pageToken", pageToken);
    const r = await gfetch(`/calendars/${encodeURIComponent(calendarId)}/events?${q}`);
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !Array.isArray(j.items)) {
      return { items, complete: false, error: `${r.status} ${j.error?.message || "unexpected payload"}` };
    }
    items.push(...j.items);
    if (!j.nextPageToken) return { items, complete: true };
    pageToken = j.nextPageToken;
  }
  return { items, complete: false, error: "page cap (20) reached" };
}

// One instance; null when Google says it is gone (404 / 410).
export async function getEvent(calendarId: string, eventId: string): Promise<GEvent | null> {
  if (!allowed(calendarId)) throw new PlannerRefusal("calendar_not_allowed", `Refused to read ${calendarId}`);
  const r = await gfetch(`/calendars/${encodeURIComponent(calendarId)}/events/${encodeURIComponent(eventId)}`);
  if (r.status === 404 || r.status === 410) return null;
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(`Google GET ${r.status}: ${j.error?.message || "error"}`);
  return j as GEvent;
}

// The only write. Allowlist before any network call.
export async function patchDescription(calendarId: string, eventId: string, description: string): Promise<GEvent> {
  assertWritableFor(calendarId, scope);
  const body = patchBody(description);
  const r = await gfetch(`/calendars/${encodeURIComponent(calendarId)}/events/${encodeURIComponent(eventId)}?sendUpdates=none`, {
    method: "PATCH", body: JSON.stringify(body),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(`Google PATCH ${r.status}: ${j.error?.message || "error"}`);
  return j as GEvent;
}

// The one INSERT (264): a person putting their planner series on their own
// Google Calendar, on a button press. Same calendar lock as every write, then a
// body of fixed fields only (core.assertInsertBody), sendUpdates=none.
export async function insertSeriesEvent(calendarId: string, body: Record<string, unknown>): Promise<GEvent> {
  assertWritableFor(calendarId, scope);
  assertInsertBody(body);
  const r = await gfetch(`/calendars/${encodeURIComponent(calendarId)}/events?sendUpdates=none`, {
    method: "POST", body: JSON.stringify(body),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok || !j.id) throw new Error(`Google insert ${r.status}: ${j.error?.message || "no event id"}`);
  return j as GEvent;
}
