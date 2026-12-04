-- =============================================================================
-- 260 — Block Planner: connect Google by signing in (OAuth), no key file
-- =============================================================================
-- comewith.org's Google Cloud org enforces iam.disableServiceAccountKeyCreation
-- (Secure by Default), and disabling it did not take on 2026-12-04. Keith chose
-- the no-key route: an INTERNAL OAuth app in project comewith-planner, one
-- "Connect Google" click as berky@comewith.org. Internal apps are not subject to
-- the 7-day refresh-token expiry of External apps in testing, and the 15-minute
-- cron keeps the token in use, so it does not lapse from idleness either.
--
--   * planner_oauth_states   — one row per sign-in attempt (state + PKCE verifier,
--                              10-minute life). Owner-readable only.
--   * the refresh token      — in Supabase VAULT ('planner_google_refresh_token'),
--                              never in a table, written and read only through two
--                              security-definer functions granted to service_role.
--   * planner_state          — + google_account / google_connected_at, so the page
--                              can say WHO is connected.
--
-- Additive only. Safe to re-run.
-- =============================================================================
begin;

create table if not exists public.planner_oauth_states (
  state          text primary key check (length(state) >= 32),
  code_verifier  text not null check (length(code_verifier) >= 43),
  owner_user_id  uuid not null references public.profiles(id),
  created_at     timestamptz not null default now(),
  expires_at     timestamptz not null default now() + interval '10 minutes'
);
alter table public.planner_oauth_states enable row level security;
drop policy if exists planner_oauth_states_owner_read on public.planner_oauth_states;
create policy planner_oauth_states_owner_read on public.planner_oauth_states
  for select to authenticated using (owner_user_id = auth.uid() and public.is_admin());
revoke all on public.planner_oauth_states from anon;

alter table public.planner_state
  add column if not exists google_account       text,
  add column if not exists google_connected_at  timestamptz;

-- Store (or clear, with null) the Google refresh token. Service role only.
create or replace function public.planner_set_google_token(p_token text, p_account text)
returns void
language plpgsql
security definer
set search_path = public, vault
as $$
declare v_id uuid;
begin
  select id into v_id from vault.secrets where name = 'planner_google_refresh_token';
  if p_token is null then
    if v_id is not null then delete from vault.secrets where id = v_id; end if;
    update public.planner_state set google_account = null, google_connected_at = null where id;
    return;
  end if;
  if v_id is null then
    perform vault.create_secret(p_token, 'planner_google_refresh_token', 'Block Planner Google OAuth refresh token (260)');
  else
    perform vault.update_secret(v_id, p_token);
  end if;
  update public.planner_state set google_account = p_account, google_connected_at = now() where id;
end;
$$;
revoke all on function public.planner_set_google_token(text, text) from public, anon, authenticated;
grant execute on function public.planner_set_google_token(text, text) to service_role;

create or replace function public.planner_google_refresh_token()
returns text
language sql
security definer
set search_path = public, vault
as $$
  select decrypted_secret from vault.decrypted_secrets where name = 'planner_google_refresh_token' limit 1;
$$;
revoke all on function public.planner_google_refresh_token() from public, anon, authenticated;
grant execute on function public.planner_google_refresh_token() to service_role;

commit;
