-- PHASE 3: FINAL CLEANUP
-- Run this in Supabase Dashboard -> SQL Editor after testing passes.

-- 1. Remove the temporary test_migration schema
drop schema if exists test_migration cascade;

-- 2. Drop the legacy platoon column from public.cadets (platoons now live only in cadet_grades.designation)
alter table public.cadets drop column if exists platoon;
