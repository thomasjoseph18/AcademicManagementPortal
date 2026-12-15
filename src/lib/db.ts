import { supabase } from "./supabase";

export type Role = "professor" | "enumerator";
export type SessionStatus = "Draft" | "Submitted" | "Under Review" | "Approved & Locked";
export type AssessmentStatus = "Draft" | "Published" | "Locked";

export interface ProfileRow {
  id: string;
  email: string;
  full_name: string;
  role: Role;
  title: string;
  active: boolean;
}

export interface StudentRow {
  id: string;
  roll_number: string;
  full_name: string;
  email: string;
  department: string;
  semester: number;
  attendance_pct: number;
  avg_score: number;
}

export interface AttendanceSessionRow {
  id: string;
  session_date: string;
  periods: number;
  submitted_by: string | null;
  submitted_by_name: string;
  total_students: number;
  submitted_time: string;
  status: SessionStatus;
  notes: string | null;
}

export interface AssessmentRow {
  id: string;
  name: string;
  category: string;
  assessment_date: string;
  max_marks: number;
  evaluated_count: number;
  instructions: string | null;
  status: AssessmentStatus;
}

export interface AuditLogRow {
  id: string;
  actor_id: string | null;
  actor_name: string;
  action: string;
  record_affected: string;
  summary: string;
  created_at: string;
}

export function formatShortDate(isoDate: string): string {
  const parsed = new Date(`${isoDate}T00:00:00`);
  if (Number.isNaN(parsed.getTime())) return isoDate;
  return parsed.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" });
}

export async function fetchCurrentProfile(userId: string): Promise<ProfileRow | null> {
  if (!supabase) return null;
  const { data, error } = await supabase
    .from("profiles")
    .select("id, email, full_name, role, title, active")
    .eq("id", userId)
    .maybeSingle();
  if (error || !data) return null;
  return data as ProfileRow;
}

export async function fetchStudents(): Promise<StudentRow[]> {
  if (!supabase) return [];
  const { data, error } = await supabase
    .from("students")
    .select("id, roll_number, full_name, email, department, semester, attendance_pct, avg_score")
    .order("roll_number", { ascending: true });
  if (error || !data) throw error ?? new Error("Failed to load students");
  return data.map((s) => ({
    ...s,
    attendance_pct: Number(s.attendance_pct),
    avg_score: Number(s.avg_score),
  }));
}

export async function fetchAttendanceSessions(): Promise<AttendanceSessionRow[]> {
  if (!supabase) return [];
  const { data, error } = await supabase
    .from("attendance_sessions")
    .select("id, session_date, periods, submitted_by, submitted_by_name, total_students, submitted_time, status, notes")
    .order("session_date", { ascending: false });
  if (error || !data) throw error ?? new Error("Failed to load attendance sessions");
  return data as AttendanceSessionRow[];
}

export async function fetchAssessments(): Promise<AssessmentRow[]> {
  if (!supabase) return [];
  const { data, error } = await supabase
    .from("assessments")
    .select("id, name, category, assessment_date, max_marks, evaluated_count, instructions, status")
    .order("assessment_date", { ascending: false });
  if (error || !data) throw error ?? new Error("Failed to load assessments");
  return data.map((a) => ({
    ...a,
    max_marks: Number(a.max_marks),
  }));
}

export async function fetchAuditLogs(): Promise<AuditLogRow[]> {
  if (!supabase) return [];
  const { data, error } = await supabase
    .from("audit_logs")
    .select("id, actor_id, actor_name, action, record_affected, summary, created_at")
    .order("created_at", { ascending: false })
    .limit(100);
  if (error || !data) throw error ?? new Error("Failed to load audit logs");
  return data as AuditLogRow[];
}

export async function appendAuditLog(entry: {
  actor_id?: string | null;
  actor_name: string;
  action: string;
  record_affected: string;
  summary: string;
}): Promise<void> {
  if (!supabase) return;
  await supabase.from("audit_logs").insert({
    actor_id: entry.actor_id ?? null,
    actor_name: entry.actor_name,
    action: entry.action,
    record_affected: entry.record_affected,
    summary: entry.summary,
  });
}

export async function saveAttendanceSession(input: {
  session_date: string;
  periods: number;
  submitted_by?: string | null;
  submitted_by_name: string;
  total_students: number;
  status: SessionStatus;
  notes?: string;
}): Promise<AttendanceSessionRow | null> {
  if (!supabase) return null;
  const nowTime = new Date().toLocaleTimeString("en-US", { hour: "2-digit", minute: "2-digit" });
  const { data, error } = await supabase
    .from("attendance_sessions")
    .upsert(
      {
        session_date: input.session_date,
        periods: input.periods,
        submitted_by: input.submitted_by ?? null,
        submitted_by_name: input.submitted_by_name,
        total_students: input.total_students,
        submitted_time: nowTime,
        status: input.status,
        notes: input.notes ?? null,
      },
      { onConflict: "session_date" },
    )
    .select()
    .single();
  if (error) throw error;
  return data as AttendanceSessionRow;
}

export async function upsertStudents(
  rows: Array<{
    roll_number: string;
    full_name: string;
    email: string;
    department?: string;
    semester?: number;
    attendance_pct?: number;
    avg_score?: number;
  }>,
): Promise<StudentRow[]> {
  if (!supabase) throw new Error("Supabase is not configured");
  const payload = rows.map((r) => ({
    roll_number: r.roll_number.trim(),
    full_name: r.full_name.trim(),
    email: r.email.trim().toLowerCase(),
    department: r.department?.trim() || "Computer Science",
    semester: r.semester ?? 5,
    attendance_pct: r.attendance_pct ?? 100,
    avg_score: r.avg_score ?? 0,
  }));
  const { data, error } = await supabase
    .from("students")
    .upsert(payload, { onConflict: "roll_number" })
    .select("id, roll_number, full_name, email, department, semester, attendance_pct, avg_score");
  if (error) throw error;
  return (data ?? []).map((s) => ({
    ...s,
    attendance_pct: Number(s.attendance_pct),
    avg_score: Number(s.avg_score),
  }));
}

export async function createAssessmentRecord(input: {
  name: string;
  category: string;
  assessment_date: string;
  max_marks: number;
  instructions?: string;
  status?: AssessmentStatus;
  created_by?: string | null;
}): Promise<AssessmentRow | null> {
  if (!supabase) return null;
  const { data, error } = await supabase
    .from("assessments")
    .insert({
      name: input.name,
      category: input.category,
      assessment_date: input.assessment_date,
      max_marks: input.max_marks,
      instructions: input.instructions ?? null,
      status: input.status ?? "Draft",
      created_by: input.created_by ?? null,
    })
    .select()
    .single();
  if (error) throw error;
  return { ...data, max_marks: Number(data.max_marks) } as AssessmentRow;
}
