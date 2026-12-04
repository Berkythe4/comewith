// node --test supabase/functions/block-planner-oauth/oauth.test.ts
import { test } from "node:test";
import assert from "node:assert/strict";
import { authUrl, back, idTokenEmail, judgeCallback, pkceChallenge, randomToken, REDIRECT_URI } from "./oauth.ts";

const idt = (claims: object) => "h." + btoa(JSON.stringify(claims)).replace(/=+$/, "").replace(/\+/g, "-").replace(/\//g, "_") + ".s";
const OWNER = "berky@comewith.org";
const fresh = { expires_at: new Date(Date.now() + 60000).toISOString() };
const ok = { refresh_token: "1//rt", id_token: idt({ email: OWNER, email_verified: true }) };

test("PKCE: S256 of the RFC 7636 example verifier", async () => {
  assert.equal(await pkceChallenge("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk"), "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM");
  assert.ok(randomToken(32).length >= 43);
  assert.notEqual(randomToken(), randomToken());
});

test("auth URL asks for offline access, calendar.events only, and the fixed redirect", () => {
  const u = new URL(authUrl({ clientId: "cid", state: "s".repeat(43), challenge: "c", loginHint: OWNER }));
  assert.equal(u.searchParams.get("redirect_uri"), REDIRECT_URI);
  assert.equal(u.searchParams.get("access_type"), "offline");
  assert.equal(u.searchParams.get("prompt"), "consent");
  assert.equal(u.searchParams.get("code_challenge_method"), "S256");
  assert.equal(u.searchParams.get("scope"), "openid email https://www.googleapis.com/auth/calendar.events");
  assert.equal(u.searchParams.get("login_hint"), OWNER);
});

test("id_token email", () => {
  assert.equal(idTokenEmail(ok.id_token), OWNER);
  assert.equal(idTokenEmail(idt({ email: "x@y.z", email_verified: false })), null);
  assert.equal(idTokenEmail("garbage"), null);
  assert.equal(idTokenEmail(undefined), null);
});

test("callback: the happy path stores the token for the owner", () => {
  const v = judgeCallback({ stateRow: fresh, tokenOk: true, tokenResponse: ok, ownerEmail: OWNER, now: Date.now() });
  assert.deepEqual(v, { ok: true, refreshToken: "1//rt", account: OWNER });
});

test("callback refusals, each with a reason a person can act on", () => {
  const base = { stateRow: fresh, tokenOk: true, tokenResponse: ok, ownerEmail: OWNER, now: Date.now() };
  const why = (o: object) => { const v: any = judgeCallback({ ...base, ...o }); assert.equal(v.ok, false); return v.why as string; };
  assert.match(why({ googleError: "access_denied" }), /cancelled/);
  assert.match(why({ stateRow: null }), /already used/);
  assert.match(why({ stateRow: { expires_at: new Date(Date.now() - 1000).toISOString() } }), /10 minutes/);
  assert.match(why({ tokenOk: false, tokenResponse: { error: "invalid_grant" } }), /invalid_grant/);
  assert.match(why({ tokenResponse: { ...ok, id_token: idt({ email: "keith.berkman@gmail.com" }) } }), /signed in as keith\.berkman@gmail\.com/);
  assert.match(why({ tokenResponse: { id_token: ok.id_token } }), /offline access/);
});

test("back-to-planner URL", () => {
  assert.equal(back("connected", OWNER), "https://comewith.org/planner?google=connected&why=berky%40comewith.org");
});
