-- PHASE 2B: PRODUCTION SUPABASE-ONLY MIGRATION
-- Run ONLY after phase2_test_on_copy.sql passes and you are ready to switch.
-- Keeps cadets.platoon column intact until testing is complete and approved for drop.

begin;

-- 1. Clean up duplicate Omaliao attendance & extra/unlinked rows (matching 1st Sem 304 roster)
update public.attendance a
set cadet_id = '2026-0087'
where a.cadet_id in ('2026-0326', '2026-0331')
  and not exists (
    select 1 from public.attendance b
    where b.cadet_id = '2026-0087' and b.att_date = a.att_date
  );
delete from public.attendance where cadet_id in ('2026-0326', '2026-0331');

delete from public.cadets c
where c.id in ('2026-0326', '2026-0331')
   or not exists (
     select 1 from public.cadet_grades g
     where g.semester = '1st' and lower(trim(g.name)) = lower(trim(c.name))
   );

delete from public.cadet_grades g
where g.semester = '2nd'
  and lower(trim(g.name)) not in (
    select lower(trim(name)) from public.cadet_grades where semester = '1st'
  );
delete from public.cadet_grades a
using public.cadet_grades b
where a.semester = b.semester
  and lower(trim(a.name)) = lower(trim(b.name))
  and a.id > b.id;

-- 2. Master `cadets` qr_value + `cadet_grades` FK (`cadet_id`) & school year (`ay`)
alter table public.cadets add column if not exists qr_value text not null default '';
update public.cadets set qr_value = id where qr_value = '';

alter table public.cadet_grades add column if not exists cadet_id text;
alter table public.cadet_grades add column if not exists ay text not null default '2026-2027';

update public.cadet_grades g
set cadet_id = c.id,
    designation = case when trim(coalesce(g.designation, '')) = '' then coalesce(c.platoon, '') else g.designation end
from public.cadets c
where lower(trim(c.name)) = lower(trim(g.name));

alter table public.cadet_grades
  drop constraint if exists fk_cadet_grades_cadet;
alter table public.cadet_grades
  add constraint fk_cadet_grades_cadet
  foreign key (cadet_id) references public.cadets(id)
  on update cascade on delete cascade;

alter table public.cadet_grades
  drop constraint if exists uq_cadet_grades_sem_ay;
alter table public.cadet_grades
  add constraint uq_cadet_grades_sem_ay
  unique (cadet_id, semester, ay);

create index if not exists idx_cadet_grades_cadet on public.cadet_grades (cadet_id, semester, ay);

-- 3. Trigger: Name changes in `cadets` sync automatically to `cadet_grades` & `attendance`
--    (Never touches scores, attendance arrays, or demerits)
create or replace function public.sync_cadet_name_trg()
returns trigger
language plpgsql
security definer
set search_path = public
as $$
begin
  if new.name is distinct from old.name then
    update public.cadet_grades set name = new.name, updated_at = now() where cadet_id = new.id;
    update public.attendance   set cadet_name = new.name, updated_at = now() where cadet_id = new.id;
  end if;
  return new;
end;
$$;

drop trigger if exists trg_sync_cadet_name on public.cadets;
create trigger trg_sync_cadet_name
after update of name on public.cadets
for each row execute function public.sync_cadet_name_trg();

-- 4. Semester Views (obeying the exact same RLS rules via security_invoker = true)
create or replace view public.cadets_1st_sem_grades
with (security_invoker = true) as
select g.*, c.qr_value
from public.cadet_grades g
join public.cadets c on c.id = g.cadet_id
where g.semester = '1st';

create or replace view public.cadets_2nd_sem_grades
with (security_invoker = true) as
select g.*, c.qr_value
from public.cadet_grades g
join public.cadets c on c.id = g.cadet_id
where g.semester = '2nd';

-- 5. Admin RLS Policies (Only authenticated users in `public.admin_users` can read/edit)
create or replace function public.is_rotc_admin()
returns boolean
language sql
stable
security definer
set search_path = public
as $$
  select exists(
    select 1 from public.admin_users
    where lower(email) = lower(coalesce(auth.jwt()->>'email', ''))
  );
$$;

grant usage on schema public to authenticated;
grant select, insert, update, delete on
  public.cadets, public.attendance, public.cadet_grades, public.grade_config,
  public.platoons, public.org_nodes, public.activities
  to authenticated;
grant select on public.cadets_1st_sem_grades, public.cadets_2nd_sem_grades to authenticated;
grant usage, select on all sequences in schema public to authenticated;

do $$
declare
  t text;
begin
  foreach t in array array['cadets','attendance','cadet_grades','grade_config'] loop
    execute format('drop policy if exists "Admin full access %I" on public.%I', t, t);
    execute format('create policy "Admin full access %I" on public.%I for all to authenticated using (public.is_rotc_admin()) with check (public.is_rotc_admin())', t, t);
  end loop;
  foreach t in array array['platoons','org_nodes','activities'] loop
    execute format('drop policy if exists "Admin write %I" on public.%I', t, t);
    execute format('create policy "Admin write %I" on public.%I for all to authenticated using (public.is_rotc_admin()) with check (public.is_rotc_admin())', t, t);
  end loop;
end $$;

-- 6. Private server-only secrets & scanner sessions (never readable by anon or authenticated)
create schema if not exists private_secrets;
revoke all on schema private_secrets from public, anon, authenticated;

create table if not exists private_secrets.app_secrets (
  key text primary key,
  val text not null
);
create table if not exists private_secrets.scanner_sessions (
  token text primary key,
  expires_at timestamptz not null
);
revoke all on all tables in schema private_secrets from public, anon, authenticated;

-- 7. Public QR Search RPC (returns only id, name, qr_value; max 8 rows; anon cannot read table directly)
create or replace function public.public_search_cadets(p_query text)
returns table(id text, name text, qr_value text)
language plpgsql
security definer
set search_path = public
as $$
declare
  v_q text := regexp_replace(lower(trim(coalesce(p_query, ''))), '\s+', ' ', 'g');
  v_words text[];
begin
  if length(v_q) < 3 then
    return;
  end if;
  v_words := string_to_array(v_q, ' ');
  return query
  select c.id, c.name, c.qr_value
  from public.cadets c
  where not exists (
    select 1 from unnest(v_words) as w
    where position(w in lower(c.name)) = 0
  )
  order by c.id asc
  limit 8;
end;
$$;
grant execute on function public.public_search_cadets(text) to anon, authenticated;

-- 8. Public Platoons RPC (reads current semester designation without exposing grades/IDs)
create or replace function public.public_get_platoon_rosters(p_semester text default '2nd')
returns table(designation text, name text)
language sql
security definer
set search_path = public
as $$
  select g.designation, c.name
  from public.cadet_grades g
  join public.cadets c on c.id = g.cadet_id
  where g.semester = case when p_semester = '1st' then '1st' else '2nd' end
    and trim(coalesce(g.designation, '')) <> ''
  order by g.designation, c.name;
$$;
grant execute on function public.public_get_platoon_rosters(text) to anon, authenticated;

-- 9. Scanner RPCs (server-side password check + session token + duplicate-safe scan)
create or replace function public.scanner_login(p_password text)
returns jsonb
language plpgsql
security definer
set search_path = public, private_secrets
as $$
declare
  v_expected text;
  v_tok text;
begin
  select val into v_expected from private_secrets.app_secrets where key = 'SCAN_PASSWORD';
  if coalesce(trim(v_expected), '') = '' then
    return jsonb_build_object('success', false, 'code', 'NOT_CONFIGURED', 'message', 'SCAN_PASSWORD is not set in private_secrets.app_secrets.');
  end if;
  if trim(coalesce(p_password, '')) = '' then
    return jsonb_build_object('success', false, 'code', 'PIN_REQUIRED', 'message', 'Enter the password.');
  end if;
  if trim(p_password) <> trim(v_expected) then
    return jsonb_build_object('success', false, 'code', 'UNAUTHORIZED', 'message', 'Wrong password.');
  end if;
  delete from private_secrets.scanner_sessions where expires_at < now();
  v_tok := replace(gen_random_uuid()::text || gen_random_uuid()::text, '-', '');
  insert into private_secrets.scanner_sessions(token, expires_at) values (v_tok, now() + interval '6 hours');
  return jsonb_build_object('success', true, 'code', 'OK', 'token', v_tok);
end;
$$;
grant execute on function public.scanner_login(text) to anon, authenticated;

create or replace function public.scanner_record_scan(p_token text, p_raw text, p_mode text)
returns jsonb
language plpgsql
security definer
set search_path = public, private_secrets
as $$
declare
  v_ok boolean;
  v_text text := regexp_replace(split_part(coalesce(p_raw, ''), '|', 1), '\s+', ' ', 'g');
  v_mode text := case when upper(coalesce(p_mode, 'IN')) = 'OUT' then 'OUT' else 'IN' end;
  v_cadet record;
  v_desig text := '';
  v_now timestamptz := now() at time zone 'Asia/Manila';
  v_today text := to_char(now() at time zone 'Asia/Manila', 'YYYY-MM-DD');
  v_time_sheet text := to_char(now() at time zone 'Asia/Manila', 'HH12:MI:SS AM');
  v_time_short text := to_char(now() at time zone 'Asia/Manila', 'HH12:MI AM');
  v_hhmm text := to_char(now() at time zone 'Asia/Manila', 'HH24:MI');
  v_sem text := case when (now() at time zone 'Asia/Manila')::date <= date '2026-12-12' then '1st' else '2nd' end;
  v_att record;
  v_status text;
  v_score text;
begin
  select exists(select 1 from private_secrets.scanner_sessions where token = coalesce(p_token, '') and expires_at > now()) into v_ok;
  if not v_ok then
    return jsonb_build_object('success', false, 'code', 'UNAUTHORIZED', 'message', 'Scanner locked. Enter the password again.');
  end if;

  v_text := trim(v_text);
  if v_text = '' or length(v_text) > 80 then
    return jsonb_build_object('success', false, 'code', 'INVALID_QR', 'message', 'Unrecognized QR code.');
  end if;

  select c.id, c.name, c.qr_value into v_cadet
  from public.cadets c
  where lower(c.id) = lower(v_text) or lower(c.qr_value) = lower(v_text) or lower(trim(c.name)) = lower(v_text)
  order by case when lower(c.id) = lower(v_text) then 0 else 1 end
  limit 1;

  if v_cadet.id is null then
    return jsonb_build_object('success', false, 'code', 'NOT_REGISTERED', 'message', v_text || ' is not registered.');
  end if;

  select g.designation into v_desig from public.cadet_grades g
  where g.cadet_id = v_cadet.id and g.semester = v_sem
  order by g.id desc limit 1;

  select * into v_att from public.attendance where cadet_id = v_cadet.id and att_date = v_today limit 1;

  if v_mode = 'OUT' then
    if v_hhmm < '11:00' then
      return jsonb_build_object('success', false, 'code', 'TOO_EARLY', 'id', v_cadet.id, 'name', v_cadet.name, 'message', 'Time-Out starts at 11:00 AM, ' || v_cadet.name || '.');
    end if;
    if v_att.id is null then
      return jsonb_build_object('success', false, 'code', 'NO_TIME_IN', 'id', v_cadet.id, 'name', v_cadet.name, 'message', v_cadet.name || ', you have no Time-In today.');
    end if;
    if trim(coalesce(v_att.time_out, '')) <> '' then
      return jsonb_build_object('success', false, 'code', 'ALREADY_TIMED_OUT', 'id', v_cadet.id, 'name', v_cadet.name, 'date', v_today, 'timeIn', v_att.time_in, 'timeOut', v_att.time_out, 'message', v_cadet.name || ', your Time-Out is already recorded.');
    end if;
    update public.attendance set time_out = v_time_sheet, updated_at = now() where id = v_att.id;
    return jsonb_build_object('success', true, 'code', 'OK', 'action', 'TIME_OUT', 'id', v_cadet.id, 'name', v_cadet.name, 'date', v_today, 'time', v_time_short, 'status', v_att.status, 'timeIn', v_att.time_in, 'message', 'Goodbye ' || v_cadet.name || '! Time-Out recorded at ' || v_time_short);
  end if;

  if v_att.id is null then
    v_status := case when v_hhmm > '08:00' then 'Late' else 'Present' end;
    v_score := case when v_status = 'Late' then '3' else '5' end;
    insert into public.attendance(cadet_id, cadet_name, platoon, att_date, time_in, status, time_out, score)
    values (v_cadet.id, v_cadet.name, coalesce(v_desig, ''), v_today, v_time_sheet, v_status, '', v_score);
    return jsonb_build_object('success', true, 'code', 'OK', 'action', 'TIME_IN', 'id', v_cadet.id, 'name', v_cadet.name, 'date', v_today, 'time', v_time_short, 'status', v_status, 'score', v_score::int, 'message', 'Welcome ' || v_cadet.name || '! Time-In recorded at ' || v_time_short);
  end if;

  return jsonb_build_object('success', false, 'code', 'ALREADY_COMPLETE', 'action', 'NONE', 'id', v_cadet.id, 'name', v_cadet.name, 'date', v_today, 'timeIn', v_att.time_in, 'status', v_att.status, 'score', v_att.score, 'message', v_cadet.name || ', your attendance is already recorded today.');
end;
$$;
grant execute on function public.scanner_record_scan(text, text, text) to anon, authenticated;

create or replace function public.scanner_set_score(p_token text, p_id text, p_score int)
returns jsonb
language plpgsql
security definer
set search_path = public, private_secrets
as $$
declare
  v_ok boolean;
  v_today text := to_char(now() at time zone 'Asia/Manila', 'YYYY-MM-DD');
  v_att record;
  v_name text;
begin
  select exists(select 1 from private_secrets.scanner_sessions where token = coalesce(p_token, '') and expires_at > now()) into v_ok;
  if not v_ok then
    return jsonb_build_object('success', false, 'code', 'UNAUTHORIZED', 'message', 'Scanner locked. Enter the password again.');
  end if;
  if p_score not in (4, 5) then
    return jsonb_build_object('success', false, 'code', 'BAD_SCORE', 'message', 'Score must be 5 or 4.');
  end if;
  select name into v_name from public.cadets where id = p_id;
  select * into v_att from public.attendance where cadet_id = p_id and att_date = v_today limit 1;
  if v_att.id is null then
    return jsonb_build_object('success', false, 'code', 'NO_TIME_IN', 'id', p_id, 'name', coalesce(v_name, p_id), 'message', 'Scan the QR first.');
  end if;
  if v_att.status ~* 'late' then
    return jsonb_build_object('success', false, 'code', 'LATE_LOCKED', 'id', p_id, 'name', coalesce(v_name, p_id), 'message', 'Late arrivals are always scored 3.');
  end if;
  update public.attendance set score = p_score::text, updated_at = now() where id = v_att.id;
  return jsonb_build_object('success', true, 'code', 'OK', 'action', 'SCORE_SET', 'id', p_id, 'name', coalesce(v_name, p_id), 'score', p_score);
end;
$$;
grant execute on function public.scanner_set_score(text, text, int) to anon, authenticated;

-- 10. Atomic Admin Add Cadets RPC (creates cadet + grade row together, generates ID & qr_value, skips duplicates, rejects unknown platoons)
create or replace function public.admin_add_cadets_atomic(
  p_people jsonb,
  p_semester text,
  p_ay text,
  p_session_count int default 8
)
returns jsonb
language plpgsql
security definer
set search_path = public
as $$
declare
  v_sem text := case when p_semester = '2nd' then '2nd' else '1st' end;
  v_ay text := coalesce(nullif(trim(p_ay), ''), '2026-2027');
  v_sess int := greatest(1, least(20, coalesce(p_session_count, 8)));
  v_year text := to_char(now() at time zone 'Asia/Manila', 'YYYY');
  v_seq int := 0;
  v_max_nr int := 0;
  v_max_sort int := 0;
  v_item jsonb;
  v_id text;
  v_name text;
  v_platoon text;
  v_canon_platoon text;
  v_added jsonb := '[]'::jsonb;
  v_skipped jsonb := '[]'::jsonb;
  v_att jsonb := '[]'::jsonb;
  v_dem jsonb := '[]'::jsonb;
  i int;
begin
  if not public.is_rotc_admin() then
    raise exception 'Unauthorized: Admin login required.';
  end if;

  for i in 1..v_sess loop
    v_att := v_att || 'false'::jsonb;
    v_dem := v_dem || '1'::jsonb;
  end loop;

  select coalesce(max((regexp_match(id, '^' || v_year || '-(\d+)$'))[1]::int), 0) into v_seq from public.cadets;
  select coalesce(max(sort_order), 0), coalesce(max(case when nr ~ '^\d+$' then nr::int else 0 end), 0)
  into v_max_sort, v_max_nr
  from public.cadet_grades where semester = v_sem and ay = v_ay;

  for v_item in select * from jsonb_array_elements(coalesce(p_people, '[]'::jsonb)) loop
    v_name := regexp_replace(trim(coalesce(v_item->>'name', '')), '\s+', ' ', 'g');
    v_id := trim(coalesce(v_item->>'id', ''));
    v_platoon := trim(coalesce(v_item->>'platoon', ''));

    if v_name = '' then
      v_skipped := v_skipped || jsonb_build_array(jsonb_build_object('name', '', 'reason', 'Empty name'));
      continue;
    end if;

    if exists(select 1 from public.cadets where lower(trim(name)) = lower(v_name)) then
      v_skipped := v_skipped || jsonb_build_array(jsonb_build_object('name', v_name, 'reason', 'Duplicate name'));
      continue;
    end if;

    if v_id <> '' and exists(select 1 from public.cadets where lower(id) = lower(v_id)) then
      v_skipped := v_skipped || jsonb_build_array(jsonb_build_object('name', v_name, 'reason', 'Duplicate ID (' || v_id || ')'));
      continue;
    end if;

    if v_platoon <> '' then
      select p.name into v_canon_platoon from public.platoons p where lower(trim(p.name)) = lower(v_platoon) limit 1;
      if v_canon_platoon is null then
        select g.designation into v_canon_platoon from public.cadet_grades g where trim(g.designation) <> '' and lower(trim(g.designation)) = lower(v_platoon) limit 1;
      end if;
      if v_canon_platoon is null then
        raise exception 'Unrecognized platoon "%" for %', v_platoon, v_name;
      end if;
      v_platoon := v_canon_platoon;
    end if;

    if v_id = '' then
      loop
        v_seq := v_seq + 1;
        v_id := v_year || '-' || lpad(v_seq::text, 4, '0');
        exit when not exists(select 1 from public.cadets where lower(id) = lower(v_id));
      end loop;
    end if;

    insert into public.cadets(id, name, qr_value) values (v_id, v_name, v_id);

    v_max_nr := v_max_nr + 1;
    v_max_sort := v_max_sort + 1;
    insert into public.cadet_grades(semester, ay, cadet_id, nr, name, designation, gender, course, attendance, demerit, midterm, endterm, sort_order)
    values (v_sem, v_ay, v_id, v_max_nr::text, v_name, v_platoon, '', '', v_att, v_dem, '', '', v_max_sort);

    v_added := v_added || jsonb_build_array(jsonb_build_object('id', v_id, 'name', v_name, 'qr_value', v_id, 'platoon', v_platoon));
  end loop;

  return jsonb_build_object('success', true, 'added', v_added, 'skipped', v_skipped);
end;
$$;
grant execute on function public.admin_add_cadets_atomic(jsonb, text, text, int) to authenticated;

-- 11. Upsert Grades RPC (replaces delete-and-reinsert in Save & Excel Import)
create or replace function public.admin_upsert_grades(
  p_semester text,
  p_ay text,
  p_dates jsonb,
  p_session_types jsonb,
  p_rows jsonb
)
returns jsonb
language plpgsql
security definer
set search_path = public
as $$
declare
  v_sem text := case when p_semester = '2nd' then '2nd' else '1st' end;
  v_ay text := coalesce(nullif(trim(p_ay), ''), '2026-2027');
  v_row jsonb;
  v_cid text;
  v_name text;
  v_saved int := 0;
  v_idx int := 0;
begin
  if not public.is_rotc_admin() then
    raise exception 'Unauthorized: Admin login required.';
  end if;

  insert into public.grade_config(semester, ay, dates, session_types, updated_at)
  values (v_sem, v_ay, coalesce(p_dates, '[]'::jsonb), coalesce(p_session_types, '[]'::jsonb), now())
  on conflict (semester) do update
  set ay = excluded.ay, dates = excluded.dates, session_types = excluded.session_types, updated_at = now();

  for v_row in select * from jsonb_array_elements(coalesce(p_rows, '[]'::jsonb)) loop
    v_idx := v_idx + 1;
    v_name := regexp_replace(trim(coalesce(v_row->>'name', '')), '\s+', ' ', 'g');
    v_cid := trim(coalesce(v_row->>'cadet_id', ''));
    if v_name = '' then continue; end if;

    if v_cid = '' then
      select id into v_cid from public.cadets where lower(trim(name)) = lower(v_name) limit 1;
    end if;
    if v_cid is null or v_cid = '' then continue; end if;

    insert into public.cadet_grades(
      semester, ay, cadet_id, nr, name, designation, gender, course,
      attendance, demerit, midterm, endterm, sort_order, updated_at
    ) values (
      v_sem, v_ay, v_cid,
      coalesce(nullif(trim(v_row->>'nr'), ''), v_idx::text),
      v_name,
      trim(coalesce(v_row->>'designation', '')),
      trim(coalesce(v_row->>'gender', '')),
      trim(coalesce(v_row->>'course', '')),
      coalesce(v_row->'attendance', '[]'::jsonb),
      coalesce(v_row->'demerit', '[]'::jsonb),
      trim(coalesce(v_row->>'midterm', '')),
      trim(coalesce(v_row->>'endterm', '')),
      v_idx,
      now()
    )
    on conflict (cadet_id, semester, ay) do update
    set nr = excluded.nr,
        name = excluded.name,
        designation = excluded.designation,
        gender = excluded.gender,
        course = excluded.course,
        attendance = excluded.attendance,
        demerit = excluded.demerit,
        midterm = excluded.midterm,
        endterm = excluded.endterm,
        sort_order = excluded.sort_order,
        updated_at = now();

    v_saved := v_saved + 1;
  end loop;

  return jsonb_build_object('success', true, 'saved', v_saved);
end;
$$;
grant execute on function public.admin_upsert_grades(text, text, jsonb, jsonb, jsonb) to authenticated;

commit;
