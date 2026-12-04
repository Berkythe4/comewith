// block-planner-oauth — "Connect Google" for the Block Planner (migration 260).
//
// Deployed with verify_jwt = false, because Google's redirect (GET) carries no
// Supabase token. The POST actions check the caller's JWT themselves.
//
//   POST {action:'start'}       planner owner -> { url } to send the browser to
//   POST {action:'disconnect'}  planner owner -> revoke at Google + clear vault
//   GET  ?code&state | ?error   Google's redirect -> store the refresh token in
//                               vault (planner_set_google_token) -> 302 back to
//                               /planner?google=connected|error
//
// Secrets: GOOGLE_OAUTH_CLIENT_ID / GOOGLE_OAUTH_CLIENT_SECRET (set by
// scripts/set_google_oauth_client.py). The refresh token never leaves the DB
// except to Google.

import { createClient } from "npm:@supabase/supabase-js@2";
import { authUrl, back, judgeCallback, pkceChallenge, randomToken, REDIRECT_URI } from "./oauth.ts";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
};
const json = (status: number, body: unknown) =>
  new Response(JSON.stringify(body), { status, headers: { ...CORS, "Content-Type": "application/json" } });
const redirect = (to: string) => new Response(null, { status: 302, headers: { Location: to, "Cache-Control": "no-store" } });

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: CORS });
  const URL_ = Deno.env.get("SUPABASE_URL")!;
  const admin = createClient(URL_, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!, { auth: { persistSession: false } });
  const clientId = Deno.env.get("GOOGLE_OAUTH_CLIENT_ID");
  const clientSecret = Deno.env.get("GOOGLE_OAUTH_CLIENT_SECRET");
  const { data: owner } = await admin.from("profiles").select("id,email").eq("is_owner", true).maybeSingle();

  // ---- Google's redirect -------------------------------------------------------
  if (req.method === "GET") {
    const u = new URL(req.url);
    const state = u.searchParams.get("state") || "";
    const code = u.searchParams.get("code") || "";
    let stateRow: any = null;
    if (state) {
      const { data } = await admin.from("planner_oauth_states").select("*").eq("state", state).maybeSingle();
      stateRow = data;
      await admin.from("planner_oauth_states").delete().eq("state", state); // single use
    }
    let tokenOk = false, tokenResponse: any = null;
    if (!u.searchParams.get("error") && stateRow && code && clientId && clientSecret) {
      const r = await fetch("https://oauth2.googleapis.com/token", {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams({
          code, client_id: clientId, client_secret: clientSecret, redirect_uri: REDIRECT_URI,
          grant_type: "authorization_code", code_verifier: stateRow.code_verifier,
        }),
        signal: AbortSignal.timeout(15000),
      }).catch(() => null);
      tokenOk = !!r && r.ok;
      tokenResponse = r ? await r.json().catch(() => null) : null;
    }
    const verdict = judgeCallback({
      googleError: u.searchParams.get("error"), stateRow, tokenOk, tokenResponse,
      ownerEmail: owner?.email || "", now: Date.now(),
    });
    if (!verdict.ok) return redirect(back("error", verdict.why));
    if (stateRow.owner_user_id !== owner?.id) return redirect(back("error", "Only the planner's owner can connect Google."));
    const { error } = await admin.rpc("planner_set_google_token", { p_token: verdict.refreshToken, p_account: verdict.account });
    if (error) return redirect(back("error", "Signed in, but saving the connection failed: " + error.message));
    return redirect(back("connected", verdict.account));
  }

  if (req.method !== "POST") return json(405, { ok: false, error: "GET or POST only" });

  // ---- POST: the planner owner only ------------------------------------------------
  const auth = req.headers.get("Authorization") || "";
  const user = createClient(URL_, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } }, auth: { persistSession: false } });
  const { data: { user: u } } = await user.auth.getUser();
  if (!u || !owner || u.id !== owner.id) return json(403, { ok: false, error: "Only the planner's owner can connect Google." });
  const body = await req.json().catch(() => ({}));

  if (body.action === "start") {
    if (!clientId || !clientSecret) {
      return json(200, { ok: false, not_configured: true, error: "The Google sign-in app is not set up yet (setup guide, part C)." });
    }
    const state = randomToken(32), verifier = randomToken(48);
    await admin.from("planner_oauth_states").delete().lt("expires_at", new Date().toISOString());
    const { error } = await admin.from("planner_oauth_states").insert({ state, code_verifier: verifier, owner_user_id: owner.id });
    if (error) return json(500, { ok: false, error: error.message });
    return json(200, { ok: true, url: authUrl({ clientId, state, challenge: await pkceChallenge(verifier), loginHint: owner.email }) });
  }

  if (body.action === "disconnect") {
    const { data: rt } = await admin.rpc("planner_google_refresh_token");
    if (rt) await fetch("https://oauth2.googleapis.com/revoke?token=" + encodeURIComponent(rt), { method: "POST" }).catch(() => null);
    const { error } = await admin.rpc("planner_set_google_token", { p_token: null, p_account: null });
    if (error) return json(500, { ok: false, error: error.message });
    return json(200, { ok: true });
  }

  return json(400, { ok: false, error: "unknown action" });
});
