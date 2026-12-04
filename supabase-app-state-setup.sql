-- ============================================================================
-- HCV Program - Supabase connection setup (Step 1)
--
-- The full relational schema in supabase-schema.sql is the target design for
-- a proper multi-table backend. To get the app talking to a real Supabase
-- database quickly and safely (without a large, hard-to-test rewrite of every
-- screen at once), this script creates ONE table that stores the exact same
-- data shape the app already uses in memory, as a single JSONB document.
--
-- This means: real Postgres persistence, shared across everyone who opens
-- the app, survives refreshes/devices - with zero risk of breaking any
-- existing screen, because every screen keeps working exactly as before.
--
-- Run this in Supabase SQL Editor (in addition to, not instead of,
-- supabase-schema.sql if you already ran it - they don't conflict).
-- ============================================================================

create extension if not exists pgcrypto;

create table if not exists public.app_state (
  id          text primary key default 'main',
  data        jsonb not null default '{}'::jsonb,
  updated_at  timestamptz not null default now()
);

create or replace function public.set_app_state_updated_at()
returns trigger language plpgsql as $$
begin
  new.updated_at = now();
  return new;
end;
$$;

drop trigger if exists trg_app_state_updated on public.app_state;
create trigger trg_app_state_updated
  before update on public.app_state
  for each row execute function public.set_app_state_updated_at();

alter table public.app_state enable row level security;

-- No login screen exists in the app yet, so it connects using the public
-- "anon" key. This policy allows that key to read and write this one row.
-- If you add a login system later, tighten this to `to authenticated`.
drop policy if exists "public read write" on public.app_state;
create policy "public read write" on public.app_state
  for all
  to anon, authenticated
  using (true)
  with check (true);

-- Seed the single row the app reads/writes.
insert into public.app_state (id, data)
values ('main', '{}'::jsonb)
on conflict (id) do nothing;
