-- Academic Management Portal - Supabase Schema & RLS
-- Applied to project: egdbnpflkmtqzfraxqvq

create schema if not exists private;
revoke all on schema private from public;
grant usage on schema private to authenticated;

-- Generic updated_at trigger function
create or replace function private.set_updated_at()
returns trigger
language plpgsql
set search_path = ''
as $$
begin
  new.updated_at := now();
  return new;
end;
$$;

-- 1. Profiles (linked to auth.users)
create table if not exists public.profiles (
  id uuid primary key references auth.users(id) on delete cascade,
  email text not null unique,
  full_name text not null,
  role text not null default 'enumerator' check (role in ('professor', 'enumerator')),
  title text not null default 'Enumerator',
  active boolean not null default true,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

drop trigger if exists profiles_set_updated_at on public.profiles;
create trigger profiles_set_updated_at
  before update on public.profiles
  for each row execute function private.set_updated_at();

-- Helper: returns the current authenticated user's role from public.profiles
-- Kept in private schema (not exposed to Data API) to avoid RLS recursion.
create or replace function private.current_user_role()
returns text
language sql
stable
security definer
set search_path = ''
as $$
  select p.role
  from public.profiles p
  where p.id = (select auth.uid())
    and p.active = true
  limit 1;
$$;

revoke all on function private.current_user_role() from public;
grant execute on function private.current_user_role() to authenticated;

-- Auto-create profile row when a new auth user signs up.
-- Role always defaults to 'enumerator' unless promoted by a professor.
create or replace function private.handle_new_user()
returns trigger
language plpgsql
security definer
set search_path = ''
as $$
begin
  insert into public.profiles (id, email, full_name, role, title)
  values (
    new.id,
    coalesce(new.email, ''),
    coalesce(nullif(new.raw_user_meta_data ->> 'full_name', ''), split_part(coalesce(new.email, 'User'), '@', 1)),
    'enumerator',
    'Enumerator'
  )
  on conflict (id) do nothing;
  return new;
end;
$$;

drop trigger if exists on_auth_user_created on auth.users;
create trigger on_auth_user_created
  after insert on auth.users
  for each row execute function private.handle_new_user();

-- 2. Students
create table if not exists public.students (
  id uuid primary key default gen_random_uuid(),
  roll_number text not null unique,
  full_name text not null,
  email text not null unique,
  department text not null default 'Computer Science',
  semester integer not null default 5 check (semester between 1 and 8),
  attendance_pct numeric(5,2) not null default 100.00 check (attendance_pct >= 0 and attendance_pct <= 100),
  avg_score numeric(5,2) not null default 0.00 check (avg_score >= 0 and avg_score <= 100),
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

drop trigger if exists students_set_updated_at on public.students;
create trigger students_set_updated_at
  before update on public.students
  for each row execute function private.set_updated_at();

-- 3. Attendance sessions
create table if not exists public.attendance_sessions (
  id uuid primary key default gen_random_uuid(),
  session_date date not null unique,
  periods integer not null check (periods between 1 and 6),
  submitted_by uuid references public.profiles(id) on delete set null,
  submitted_by_name text not null,
  total_students integer not null default 0 check (total_students >= 0),
  submitted_time text not null default to_char(now() at time zone 'UTC', 'HH12:MI AM'),
  status text not null default 'Draft' check (status in ('Draft', 'Submitted', 'Under Review', 'Approved & Locked')),
  notes text,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create index if not exists idx_attendance_sessions_date on public.attendance_sessions(session_date desc);
create index if not exists idx_attendance_sessions_status on public.attendance_sessions(status);
create index if not exists idx_attendance_sessions_submitted_by on public.attendance_sessions(submitted_by);

drop trigger if exists attendance_sessions_set_updated_at on public.attendance_sessions;
create trigger attendance_sessions_set_updated_at
  before update on public.attendance_sessions
  for each row execute function private.set_updated_at();

-- 4. Attendance entries
create table if not exists public.attendance_entries (
  id uuid primary key default gen_random_uuid(),
  session_id uuid not null references public.attendance_sessions(id) on delete cascade,
  student_id uuid not null references public.students(id) on delete cascade,
  period_number integer not null check (period_number between 1 and 6),
  is_present boolean not null default true,
  remark text,
  unique (session_id, student_id, period_number)
);

create index if not exists idx_attendance_entries_session on public.attendance_entries(session_id);
create index if not exists idx_attendance_entries_student on public.attendance_entries(student_id);

-- 5. Assessments
create table if not exists public.assessments (
  id uuid primary key default gen_random_uuid(),
  name text not null unique,
  category text not null check (category in ('Internal Examination', 'Assignment', 'Practical', 'Seminar', 'Quiz')),
  assessment_date date not null,
  max_marks numeric(6,2) not null check (max_marks > 0),
  evaluated_count integer not null default 0 check (evaluated_count >= 0),
  instructions text,
  status text not null default 'Draft' check (status in ('Draft', 'Published', 'Locked')),
  created_by uuid references public.profiles(id) on delete set null,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create index if not exists idx_assessments_date on public.assessments(assessment_date desc);
create index if not exists idx_assessments_status on public.assessments(status);
create index if not exists idx_assessments_created_by on public.assessments(created_by);

drop trigger if exists assessments_set_updated_at on public.assessments;
create trigger assessments_set_updated_at
  before update on public.assessments
  for each row execute function private.set_updated_at();

-- 6. Marks
create table if not exists public.marks (
  id uuid primary key default gen_random_uuid(),
  assessment_id uuid not null references public.assessments(id) on delete cascade,
  student_id uuid not null references public.students(id) on delete cascade,
  score numeric(6,2) check (score >= 0),
  remark text,
  updated_by uuid references public.profiles(id) on delete set null,
  updated_at timestamptz not null default now(),
  unique (assessment_id, student_id)
);

create index if not exists idx_marks_assessment on public.marks(assessment_id);
create index if not exists idx_marks_student on public.marks(student_id);
create index if not exists idx_marks_updated_by on public.marks(updated_by);

drop trigger if exists marks_set_updated_at on public.marks;
create trigger marks_set_updated_at
  before update on public.marks
  for each row execute function private.set_updated_at();

-- 7. Audit logs
create table if not exists public.audit_logs (
  id uuid primary key default gen_random_uuid(),
  actor_id uuid references public.profiles(id) on delete set null,
  actor_name text not null,
  action text not null,
  record_affected text not null,
  summary text not null,
  created_at timestamptz not null default now()
);

create index if not exists idx_audit_logs_created_at on public.audit_logs(created_at desc);
create index if not exists idx_audit_logs_actor_id on public.audit_logs(actor_id);

-- Explicit Data API grants (authenticated only; RLS enforces row-level access)
revoke all on public.profiles, public.students, public.attendance_sessions, public.attendance_entries, public.assessments, public.marks, public.audit_logs from anon;
grant select, insert, update, delete on public.profiles, public.students, public.attendance_sessions, public.attendance_entries, public.assessments, public.marks, public.audit_logs to authenticated;

-- Enable RLS on all public tables
alter table public.profiles enable row level security;
alter table public.students enable row level security;
alter table public.attendance_sessions enable row level security;
alter table public.attendance_entries enable row level security;
alter table public.assessments enable row level security;
alter table public.marks enable row level security;
alter table public.audit_logs enable row level security;

-- RLS: profiles
create policy "profiles_select_self_or_professor" on public.profiles
  for select to authenticated
  using (id = (select auth.uid()) or private.current_user_role() = 'professor');

create policy "profiles_update_self_or_professor" on public.profiles
  for update to authenticated
  using (id = (select auth.uid()) or private.current_user_role() = 'professor')
  with check (
    private.current_user_role() = 'professor'
    or (id = (select auth.uid()) and role = private.current_user_role())
  );

create policy "profiles_professor_insert" on public.profiles
  for insert to authenticated
  with check (private.current_user_role() = 'professor');

create policy "profiles_professor_delete" on public.profiles
  for delete to authenticated
  using (private.current_user_role() = 'professor');

-- RLS: students
create policy "students_select_authenticated" on public.students
  for select to authenticated
  using (private.current_user_role() in ('professor', 'enumerator'));

create policy "students_professor_write" on public.students
  for insert to authenticated
  with check (private.current_user_role() = 'professor');

create policy "students_professor_update" on public.students
  for update to authenticated
  using (private.current_user_role() = 'professor')
  with check (private.current_user_role() = 'professor');

create policy "students_professor_delete" on public.students
  for delete to authenticated
  using (private.current_user_role() = 'professor');

-- RLS: attendance_sessions
create policy "attendance_sessions_select_authenticated" on public.attendance_sessions
  for select to authenticated
  using (private.current_user_role() in ('professor', 'enumerator'));

create policy "attendance_sessions_insert_authenticated" on public.attendance_sessions
  for insert to authenticated
  with check (
    private.current_user_role() = 'professor'
    or (
      private.current_user_role() = 'enumerator'
      and status in ('Draft', 'Submitted')
      and (submitted_by is null or submitted_by = (select auth.uid()))
    )
  );

create policy "attendance_sessions_update_role_scoped" on public.attendance_sessions
  for update to authenticated
  using (
    private.current_user_role() = 'professor'
    or (
      private.current_user_role() = 'enumerator'
      and status in ('Draft', 'Submitted')
      and (submitted_by is null or submitted_by = (select auth.uid()))
    )
  )
  with check (
    private.current_user_role() = 'professor'
    or (
      private.current_user_role() = 'enumerator'
      and status in ('Draft', 'Submitted')
      and (submitted_by is null or submitted_by = (select auth.uid()))
    )
  );

create policy "attendance_sessions_professor_delete" on public.attendance_sessions
  for delete to authenticated
  using (private.current_user_role() = 'professor');

-- RLS: attendance_entries
create policy "attendance_entries_select_authenticated" on public.attendance_entries
  for select to authenticated
  using (private.current_user_role() in ('professor', 'enumerator'));

create policy "attendance_entries_insert_role_scoped" on public.attendance_entries
  for insert to authenticated
  with check (
    private.current_user_role() = 'professor'
    or (
      private.current_user_role() = 'enumerator'
      and exists (
        select 1 from public.attendance_sessions s
        where s.id = session_id
          and s.status in ('Draft', 'Submitted')
          and (s.submitted_by is null or s.submitted_by = (select auth.uid()))
      )
    )
  );

create policy "attendance_entries_update_role_scoped" on public.attendance_entries
  for update to authenticated
  using (
    private.current_user_role() = 'professor'
    or (
      private.current_user_role() = 'enumerator'
      and exists (
        select 1 from public.attendance_sessions s
        where s.id = session_id
          and s.status in ('Draft', 'Submitted')
          and (s.submitted_by is null or s.submitted_by = (select auth.uid()))
      )
    )
  )
  with check (
    private.current_user_role() = 'professor'
    or (
      private.current_user_role() = 'enumerator'
      and exists (
        select 1 from public.attendance_sessions s
        where s.id = session_id
          and s.status in ('Draft', 'Submitted')
          and (s.submitted_by is null or s.submitted_by = (select auth.uid()))
      )
    )
  );

create policy "attendance_entries_professor_delete" on public.attendance_entries
  for delete to authenticated
  using (private.current_user_role() = 'professor');

-- RLS: assessments
create policy "assessments_select_role_scoped" on public.assessments
  for select to authenticated
  using (
    private.current_user_role() = 'professor'
    or (private.current_user_role() = 'enumerator' and status in ('Published', 'Locked'))
  );

create policy "assessments_professor_insert" on public.assessments
  for insert to authenticated
  with check (private.current_user_role() = 'professor');

create policy "assessments_professor_update" on public.assessments
  for update to authenticated
  using (private.current_user_role() = 'professor')
  with check (private.current_user_role() = 'professor');

create policy "assessments_professor_delete" on public.assessments
  for delete to authenticated
  using (private.current_user_role() = 'professor');

-- RLS: marks
create policy "marks_select_role_scoped" on public.marks
  for select to authenticated
  using (
    private.current_user_role() = 'professor'
    or (
      private.current_user_role() = 'enumerator'
      and exists (
        select 1 from public.assessments a
        where a.id = assessment_id
          and a.status in ('Published', 'Locked')
      )
    )
  );

create policy "marks_professor_insert" on public.marks
  for insert to authenticated
  with check (private.current_user_role() = 'professor');

create policy "marks_professor_update" on public.marks
  for update to authenticated
  using (private.current_user_role() = 'professor')
  with check (private.current_user_role() = 'professor');

create policy "marks_professor_delete" on public.marks
  for delete to authenticated
  using (private.current_user_role() = 'professor');

-- RLS: audit_logs (append-only for authenticated users; visible to professors)
create policy "audit_logs_professor_select" on public.audit_logs
  for select to authenticated
  using (private.current_user_role() = 'professor');

create policy "audit_logs_insert_authenticated" on public.audit_logs
  for insert to authenticated
  with check (
    private.current_user_role() in ('professor', 'enumerator')
    and (actor_id is null or actor_id = (select auth.uid()))
  );
