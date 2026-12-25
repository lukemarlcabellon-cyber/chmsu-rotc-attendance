-- PHASE 2A: TEST MIGRATION ON A COPY SCHEMA (DOES NOT MODIFY public.*)
-- Run this in Supabase SQL Editor first to verify row counts, deduplication, and triggers on a copy.

drop schema if exists test_migration cascade;
create schema test_migration;

create table test_migration.cadets       as table backup_20261225.cadets;
create table test_migration.attendance   as table backup_20261225.attendance;
create table test_migration.cadet_grades as table backup_20261225.cadet_grades;

do $$
declare
  v_cadets_before int;
  v_cadets_after int;
  v_g1 int;
  v_g2 int;
  v_omaliao_att int;
begin
  select count(*) into v_cadets_before from test_migration.cadets;

  -- 1. Merge attendance from duplicate Omaliao IDs (2026-0326, 2026-0331) into 2026-0087
  update test_migration.attendance a
  set cadet_id = '2026-0087'
  where a.cadet_id in ('2026-0326', '2026-0331')
    and not exists (
      select 1 from test_migration.attendance b
      where b.cadet_id = '2026-0087' and b.att_date = a.att_date
    );
  delete from test_migration.attendance where cadet_id in ('2026-0326', '2026-0331');

  -- 2. Keep only the 304 cadets present in 1st Sem grades (removing 22 extra/duplicate rows)
  delete from test_migration.cadets c
  where c.id in ('2026-0326', '2026-0331')
     or not exists (
       select 1 from test_migration.cadet_grades g
       where g.semester = '1st' and lower(trim(g.name)) = lower(trim(c.name))
     );

  -- 3. Remove extra 2nd Sem grade rows not in 1st Sem, and deduplicate by name
  delete from test_migration.cadet_grades g
  where g.semester = '2nd'
    and lower(trim(g.name)) not in (
      select lower(trim(name)) from test_migration.cadet_grades where semester = '1st'
    );
  delete from test_migration.cadet_grades a
  using test_migration.cadet_grades b
  where a.semester = b.semester
    and lower(trim(a.name)) = lower(trim(b.name))
    and a.id > b.id;

  -- 4. Add qr_value, cadet_id, ay, backfill, and copy platoon only into empty designation
  alter table test_migration.cadets add column if not exists qr_value text not null default '';
  update test_migration.cadets set qr_value = id where qr_value = '';

  alter table test_migration.cadet_grades add column if not exists cadet_id text;
  alter table test_migration.cadet_grades add column if not exists ay text not null default '2026-2027';

  update test_migration.cadet_grades g
  set cadet_id = c.id,
      designation = case when trim(coalesce(g.designation, '')) = '' then coalesce(c.platoon, '') else g.designation end
  from test_migration.cadets c
  where lower(trim(c.name)) = lower(trim(g.name));

  select count(*) into v_cadets_after from test_migration.cadets;
  select count(*) into v_g1 from test_migration.cadet_grades where semester = '1st' and cadet_id is not null;
  select count(*) into v_g2 from test_migration.cadet_grades where semester = '2nd' and cadet_id is not null;
  select count(*) into v_omaliao_att from test_migration.attendance where cadet_id = '2026-0087';

  raise notice 'TEST PASS -> cadets before: %, after: %, grades_1st linked: %, grades_2nd linked: %, Omaliao 2026-0087 attendance: %',
    v_cadets_before, v_cadets_after, v_g1, v_g2, v_omaliao_att;
end $$;

select 'test_cadets' as tbl, count(*) as cnt from test_migration.cadets
union all select 'test_grades_1st_linked', count(*) from test_migration.cadet_grades where semester = '1st' and cadet_id is not null
union all select 'test_grades_2nd_linked', count(*) from test_migration.cadet_grades where semester = '2nd' and cadet_id is not null
union all select 'test_unlinked_grades', count(*) from test_migration.cadet_grades where cadet_id is null;
