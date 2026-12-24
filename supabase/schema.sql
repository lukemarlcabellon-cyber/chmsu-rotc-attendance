-- CHMSU ROTC Attendance System - Supabase Mirror Schema
-- Run this once in your Supabase Dashboard -> SQL Editor -> New query

create table if not exists public.cadets (
  id text primary key,
  name text not null,
  platoon text not null default '',
  updated_at timestamptz not null default now()
);

create table if not exists public.attendance (
  id bigserial primary key,
  cadet_id text not null,
  cadet_name text not null,
  platoon text not null default '',
  att_date text not null,
  time_in text not null default '',
  status text not null default '',
  time_out text not null default '',
  score text not null default '',
  updated_at timestamptz not null default now(),
  unique (cadet_id, att_date)
);

create index if not exists idx_attendance_date on public.attendance (att_date desc);
create index if not exists idx_attendance_cadet on public.attendance (cadet_id);

-- Lock down direct public access; Apps Script uses the service_role key
alter table public.cadets enable row level security;
alter table public.attendance enable row level security;
