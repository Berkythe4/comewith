// block-planner-oauth — "Connect Google" for the Block Planner (migration 260).
//
// Deployed with verify_jwt = false, because Google's redirect (GET) carries no
// Supabase token. The POST actions check the caller's JWT themselves.
//
//   POST {action:'start'}       any active admin -> { url } to send the browser to
//   POST {action:'disconnect'}  that admin -> revoke at Google + clear their token
//
// Since 264 every admin connects THEIR OWN Google (signed in as their own
// @comewith.org address; the app is Internal, hd=comewith.org). Each token is
// stored under that person's name in vault. Nobody can connect for someone else.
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
  // The person a sign-in belongs to: an active admin, by id.
  const activeAdmin = async (id: string) => {
    const { data } = await admin.from("profiles").select("id,email,is_owner,role,deleted_at").eq("id", id).maybeSingle();
    return data && !data.deleted_at && ["master_admin", "sub_admin"].includes(data.role) ? data : null;
  };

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
    const person = stateRow ? await activeAdmin(stateRow.owner_user_id) : null;
    const verdict = judgeCallback({
      googleError: u.searchParams.get("error"), stateRow, tokenOk, tokenResponse,
      ownerEmail: person?.email || "", now: Date.now(),
    });
    if (!verdict.ok) return redirect(back("error", verdict.why));
    if (!person) return redirect(back("error", "That account can no longer use the planner."));
    const account = verdict.account.toLowerCase();
    const { error } = await admin.rpc("planner_set_google_token_for", { p_user: person.id, p_token: verdict.refreshToken, p_account: account });
    if (error) return redirect(back("error", "Signed in, but saving the connection failed: " + error.message));
    if (person.is_owner) {
      // Keith's blocks come from his four calendars (258). Keep 260's copy current
      // too, so the function deployed before 264 keeps working until it is replaced.
      await admin.rpc("planner_set_google_token", { p_token: verdict.refreshToken, p_account: account });
    } else {
      // Everyone else: their own main calendar, and nothing else (core.isAllowedFor).
      await admin.from("planner_calendars").upsert({ calendar_id: account, label: "Google Calendar", bucket: "personal", kind: "google",
        color: "#7DB8FF", writable: true, sort: 50, owner_user_id: person.id }, { onConflict: "calendar_id", ignoreDuplicates: true });
    }
    return redirect(back("connected", account));
  }

  if (req.method !== "POST") return json(405, { ok: false, error: "GET or POST only" });

  // ---- POST: any active admin, for themselves ----------------------------------------
  const auth = req.headers.get("Authorization") || "";
  const user = createClient(URL_, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } }, auth: { persistSession: false } });
  const { data: { user: u } } = await user.auth.getUser();
  const owner = u ? await activeAdmin(u.id) : null;
  if (!owner) return json(403, { ok: false, error: "Sign in to the dashboard first." });
  if (!String(owner.email || "").toLowerCase().endsWith("@comewith.org")) return json(403, { ok: false, error: "Google connects only for @comewith.org accounts." });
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
    const { data: rt } = await admin.rpc("planner_google_refresh_token_for", { p_user: owner.id });
    if (rt) await fetch("https://oauth2.googleapis.com/revoke?token=" + encodeURIComponent(rt), { method: "POST" }).catch(() => null);
    const { error } = await admin.rpc("planner_set_google_token_for", { p_user: owner.id, p_token: null, p_account: null });
    if (error) return json(500, { ok: false, error: error.message });
    if (owner.is_owner) await admin.rpc("planner_set_google_token", { p_token: null, p_account: null });
    return json(200, { ok: true });
  }

  return json(400, { ok: false, error: "unknown action" });
});
