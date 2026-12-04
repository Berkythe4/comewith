// block-planner-oauth / oauth.ts — the rules of "Connect Google", no I/O.
// Tested by oauth.test.ts (node --test). index.ts does the HTTP.

// The callback URL is a CONSTANT, never derived from req.url: behind Supabase's
// proxy the two differ, and Google refuses a redirect_uri that does not match
// the one registered on the client byte for byte (same lesson as eBay, §52).
export const REDIRECT_URI = "https://yaytdosxfhcqatmhctzk.supabase.co/functions/v1/block-planner-oauth";
export const PLANNER_URL = "https://comewith.org/planner";
export const SCOPES = ["openid", "email", "https://www.googleapis.com/auth/calendar.events"];
export const STATE_TTL_MS = 10 * 60 * 1000;

export function b64url(bytes: Uint8Array): string {
  return btoa(String.fromCharCode(...bytes)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}
export function randomToken(bytes = 32): string {
  return b64url(crypto.getRandomValues(new Uint8Array(bytes)));
}
export async function pkceChallenge(verifier: string): Promise<string> {
  return b64url(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))));
}

export function authUrl(o: { clientId: string; state: string; challenge: string; loginHint?: string }): string {
  const q = new URLSearchParams({
    client_id: o.clientId,
    redirect_uri: REDIRECT_URI,
    response_type: "code",
    scope: SCOPES.join(" "),
    access_type: "offline",        // ask for a refresh token
    prompt: "consent",             // ...and get one even on a reconnect
    include_granted_scopes: "true",
    state: o.state,
    code_challenge: o.challenge,
    code_challenge_method: "S256",
    hd: "comewith.org",
  });
  if (o.loginHint) q.set("login_hint", o.loginHint);
  return "https://accounts.google.com/o/oauth2/v2/auth?" + q.toString();
}

// The id_token arrives straight from Google's token endpoint over TLS, so its
// claims can be read without verifying the signature (OIDC Core 3.1.3.7).
export function idTokenEmail(idToken: string | undefined): string | null {
  if (!idToken) return null;
  try {
    const p = idToken.split(".")[1].replace(/-/g, "+").replace(/_/g, "/");
    const claims = JSON.parse(atob(p + "=".repeat((4 - (p.length % 4)) % 4)));
    return claims.email_verified === false ? null : (claims.email || null);
  } catch { return null; }
}

export function back(result: "connected" | "error", detail?: string): string {
  const q = new URLSearchParams({ google: result });
  if (detail) q.set("why", detail.slice(0, 200));
  return `${PLANNER_URL}?${q}`;
}

// Decide what a callback means. Returns either an error (with the user-facing
// reason) or the token + account to store. Pure: the caller fetched `state` and
// `tokenResponse` and knows the owner's email.
export function judgeCallback(input: {
  googleError?: string | null;
  stateRow: { expires_at: string } | null;
  tokenOk: boolean;
  tokenResponse: { refresh_token?: string; id_token?: string; error?: string; error_description?: string } | null;
  ownerEmail: string;
  now: number;
}): { ok: true; refreshToken: string; account: string } | { ok: false; why: string } {
  if (input.googleError) {
    return { ok: false, why: input.googleError === "access_denied" ? "You cancelled on Google's screen. Press Connect Google to try again." : `Google said: ${input.googleError}` };
  }
  if (!input.stateRow) return { ok: false, why: "That sign-in link was already used or is unknown. Press Connect Google again." };
  if (new Date(input.stateRow.expires_at).getTime() < input.now) return { ok: false, why: "That sign-in took longer than 10 minutes. Press Connect Google again." };
  const t = input.tokenResponse;
  if (!input.tokenOk || !t) return { ok: false, why: `Google refused the sign-in: ${t?.error || "no response"} ${t?.error_description || ""}`.trim() };
  const email = idTokenEmail(t.id_token);
  if (!email) return { ok: false, why: "Google did not say which account signed in." };
  if (email.toLowerCase() !== input.ownerEmail.toLowerCase()) {
    return { ok: false, why: `You signed in as ${email}. The planner has to be connected as ${input.ownerEmail}.` };
  }
  if (!t.refresh_token) return { ok: false, why: "Google did not grant offline access. Press Connect Google again and allow access." };
  return { ok: true, refreshToken: t.refresh_token, account: email };
}
