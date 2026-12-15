-- Academic Management Portal - Seed Data
insert into public.students (roll_number, full_name, email, attendance_pct, avg_score)
values
  ('CS001', 'Aarav Mehta', 'aarav.mehta@northfield.edu', 94.00, 86.00),
  ('CS002', 'Diya Nair', 'diya.nair@northfield.edu', 91.00, 92.00),
  ('CS003', 'Ishaan Rao', 'ishaan.rao@northfield.edu', 78.00, 74.00),
  ('CS004', 'Meera Shah', 'meera.shah@northfield.edu', 88.00, 89.00),
  ('CS005', 'Rohan Das', 'rohan.das@northfield.edu', 72.00, 68.00),
  ('CS006', 'Sara Khan', 'sara.khan@northfield.edu', 96.00, 95.00),
  ('CS007', 'Vihaan Iyer', 'vihaan.iyer@northfield.edu', 84.00, 81.00)
on conflict (roll_number) do nothing;

insert into public.attendance_sessions (session_date, periods, submitted_by_name, total_students, submitted_time, status)
values
  ('2026-12-15', 3, 'Ananya Sen', 7, '10:42 AM', 'Under Review'),
  ('2026-12-12', 2, 'Vikram Joshi', 7, '02:18 PM', 'Approved & Locked'),
  ('2026-12-10', 3, 'Neha Kapoor', 7, '11:06 AM', 'Approved & Locked'),
  ('2026-12-08', 1, 'Ananya Sen', 7, '09:55 AM', 'Submitted'),
  ('2026-12-05', 2, 'Vikram Joshi', 7, '03:30 PM', 'Draft')
on conflict (session_date) do nothing;

insert into public.assessments (name, category, assessment_date, max_marks, evaluated_count, status)
values
  ('Internal Examination 1', 'Internal Examination', '2026-12-02', 30, 7, 'Published'),
  ('Data Structures Assignment', 'Assignment', '2026-12-09', 10, 5, 'Draft'),
  ('DBMS Practical', 'Practical', '2026-12-13', 20, 7, 'Locked'),
  ('Cloud Computing Seminar', 'Seminar', '2026-12-18', 10, 0, 'Draft')
on conflict (name) do nothing;

insert into public.marks (assessment_id, student_id, score, remark)
select
  a.id,
  s.id,
  round((s.avg_score / 100.0) * a.max_marks, 1),
  case when s.avg_score >= 90 then 'Excellent' when s.avg_score < 75 then 'Needs review' else 'Good' end
from public.assessments a
cross join public.students s
where a.name in ('Internal Examination 1', 'DBMS Practical')
on conflict (assessment_id, student_id) do nothing;

insert into public.audit_logs (actor_name, action, record_affected, summary)
select v.actor_name, v.action, v.record_affected, v.summary
from (values
  ('Prof. Maya Iyer', 'Locked attendance', 'Attendance · 12 Dec 2026', 'Status changed from Under Review to Approved & Locked'),
  ('Ananya Sen', 'Submitted attendance', 'Attendance · 15 Dec 2026', '21 period entries submitted for review'),
  ('Prof. Maya Iyer', 'Published marks', 'Internal Examination 1', '7 student results made visible'),
  ('Vikram Joshi', 'Updated draft', 'Attendance · 05 Dec 2026', '4 attendance entries updated'),
  ('Prof. Maya Iyer', 'Imported students', 'Student directory', '7 records initialized')
) as v(actor_name, action, record_affected, summary)
where not exists (select 1 from public.audit_logs limit 1);
