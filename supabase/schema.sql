-- CHMSU ROTC Attendance System - Supabase Mirror Schema
-- Run this once in your Supabase Dashboard -> SQL Editor -> New query

create table if not exists public.cadets (
  id text primary key,
  name text not null,
  qr_value text not null default '',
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

-- Grant explicit privileges to service_role
grant usage on schema public to service_role;
grant select, insert, update, delete on public.cadets to service_role;
grant select, insert, update, delete on public.attendance to service_role;
grant usage, select on all sequences in schema public to service_role;

-- Public Unit Website tables (Platoons Transparency + Organizational Charts)
create table if not exists public.platoons (
  id bigserial primary key,
  company text not null default 'Alpha',
  name text not null,
  leader text not null default '',
  area text not null default '',
  members jsonb not null default '[]'::jsonb,
  sort_order int not null default 0,
  updated_at timestamptz not null default now()
);

create table if not exists public.org_nodes (
  id bigserial primary key,
  chart text not null default 'instructors', -- 'instructors' | 'corps'
  tier text not null default 'staff',        -- 'top' | 'staff'
  role text not null,
  name text not null,
  sub text not null default '',
  photo_url text not null default '',
  sort_order int not null default 0,
  updated_at timestamptz not null default now()
);

alter table public.platoons enable row level security;
alter table public.org_nodes enable row level security;

-- Public can READ platoons & org_nodes; only service_role (Apps Script) can write
drop policy if exists "Public read platoons" on public.platoons;
create policy "Public read platoons" on public.platoons for select to anon, authenticated using (true);

drop policy if exists "Public read org_nodes" on public.org_nodes;
create policy "Public read org_nodes" on public.org_nodes for select to anon, authenticated using (true);

grant select on public.platoons, public.org_nodes to anon, authenticated;
grant select, insert, update, delete on public.platoons, public.org_nodes to service_role;
grant usage, select on all sequences in schema public to service_role;

-- Homepage Recent Activities / Events showcase
create table if not exists public.activities (
  id bigserial primary key,
  title text not null,
  event_date text not null default '',
  summary text not null default '',
  photo_url text not null default '',
  fb_url text not null default '',
  sort_order int not null default 0,
  updated_at timestamptz not null default now()
);

alter table public.activities enable row level security;

drop policy if exists "Public read activities" on public.activities;
create policy "Public read activities" on public.activities for select to anon, authenticated using (true);

grant select on public.activities to anon, authenticated;
grant select, insert, update, delete on public.activities to service_role;
grant usage, select on all sequences in schema public to service_role;

-- Admin Google-login allowlist (only emails here can access /admin/)
create table if not exists public.admin_users (
  email text primary key,
  role text not null default 'admin',
  created_at timestamptz not null default now()
);

alter table public.admin_users enable row level security;
grant select, insert, update, delete on public.admin_users to service_role;

-- Seed initial unit admin email (add more officer Gmail accounts here anytime)
insert into public.admin_users (email, role)
values ('chmsurotcunits1@gmail.com', 'admin')
on conflict (email) do nothing;

-- Grade Encoding (1st Sem / 2nd Sem)
create table if not exists public.grade_config (
  semester text primary key, -- '1st' | '2nd'
  ay text not null default '2026-2027',
  dates jsonb not null default '[]'::jsonb,
  session_types jsonb not null default '[]'::jsonb,
  updated_at timestamptz not null default now()
);

create table if not exists public.cadet_grades (
  id bigserial primary key,
  semester text not null default '1st',
  nr text not null default '',
  name text not null,
  designation text not null default '',
  gender text not null default '',
  course text not null default '',
  attendance jsonb not null default '[]'::jsonb,
  demerit jsonb not null default '[]'::jsonb,
  midterm text not null default '',
  endterm text not null default '',
  sort_order int not null default 0,
  updated_at timestamptz not null default now()
);

create index if not exists idx_cadet_grades_sem on public.cadet_grades (semester, sort_order);
alter table public.grade_config enable row level security;
alter table public.cadet_grades enable row level security;
grant select, insert, update, delete on public.grade_config, public.cadet_grades to service_role;
grant usage, select on all sequences in schema public to service_role;
