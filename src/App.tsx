import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { isSupabaseConfigured, supabase } from "./lib/supabase";
import {
  appendAuditLog,
  createAssessmentRecord,
  fetchAssessments,
  fetchAttendanceSessions,
  fetchAuditLogs,
  fetchCurrentProfile,
  fetchStudents,
  formatShortDate,
  saveAttendanceSession,
  upsertStudents,
  type ProfileRow,
} from "./lib/db";
import {
  Activity,
  AlertCircle,
  ArrowLeft,
  ArrowRight,
  BarChart3,
  Bell,
  BookOpen,
  Calendar,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  ClipboardCheck,
  Clock3,
  Download,
  FileBarChart,
  FileSpreadsheet,
  Filter,
  GraduationCap,
  History,
  Home,
  Import,
  LayoutDashboard,
  Lock,
  LogOut,
  Mail,
  Menu,
  MoreHorizontal,
  Plus,
  RefreshCw,
  Search,
  Settings,
  ShieldCheck,
  SlidersHorizontal,
  Sparkles,
  TrendingUp,
  Upload,
  User,
  UserCheck,
  UserCog,
  Users,
  X,
} from "lucide-react";

type Role = "professor" | "enumerator";
type Status = "Draft" | "Submitted" | "Under Review" | "Approved & Locked" | "Published" | "Locked";

const students: Array<{
  roll: string;
  name: string;
  email: string;
  attendance: number;
  score: number;
}> = [];

const sessions: Array<{
  date: string;
  periods: number;
  by: string;
  total: number;
  time: string;
  status: string;
}> = [];

const assessments: Array<{
  name: string;
  category: string;
  date: string;
  max: number;
  evaluated: number;
  status: string;
}> = [];

const professorNav = [
  ["dashboard", "Overview", LayoutDashboard],
  ["attendance", "Attendance", ClipboardCheck],
  ["assessments", "Assessments", BookOpen],
  ["students", "Students", Users],
  ["performance", "Performance", TrendingUp],
  ["reports", "Reports & exports", FileBarChart],
  ["users", "User management", UserCog],
  ["audit", "Audit logs", History],
] as const;

const enumeratorNav = [
  ["dashboard", "Dashboard", LayoutDashboard],
  ["mark", "Mark attendance", ClipboardCheck],
  ["history", "Attendance history", History],
  ["internal", "Internal marks", BookOpen],
  ["directory", "Student directory", Users],
  ["account", "My account", User],
] as const;

function Button({
  children,
  onClick,
  variant = "primary",
  disabled = false,
  className = "",
  type = "button",
}: {
  children: React.ReactNode;
  onClick?: () => void;
  variant?: "primary" | "secondary" | "danger" | "ghost";
  disabled?: boolean;
  className?: string;
  type?: "button" | "submit";
}) {
  return (
    <button
      type={type}
      disabled={disabled}
      onClick={onClick}
      className={`btn btn-${variant} ${className}`}
    >
      {children}
    </button>
  );
}

function Badge({ children, tone }: { children: React.ReactNode; tone?: string }) {
  const value = String(children).toLowerCase();
  const selected =
    tone ||
    (value.includes("lock") || value.includes("approved") || value.includes("active")
      ? "green"
      : value.includes("review") || value.includes("submitted") || value.includes("published")
        ? "blue"
        : value.includes("draft") || value.includes("pending")
          ? "amber"
          : value.includes("invalid") || value.includes("inactive")
            ? "red"
            : "slate");
  return <span className={`badge badge-${selected}`}>{children}</span>;
}

function Card({
  children,
  className = "",
  title,
  action,
}: {
  children: React.ReactNode;
  className?: string;
  title?: string;
  action?: React.ReactNode;
}) {
  return (
    <section className={`card ${className}`}>
      {title && (
        <div className="card-head">
          <h3>{title}</h3>
          {action}
        </div>
      )}
      {children}
    </section>
  );
}

function PageTitle({
  title,
  description,
  actions,
}: {
  title: string;
  description: string;
  actions?: React.ReactNode;
}) {
  return (
    <div className="page-title">
      <div>
        <div className="breadcrumbs">
          CS Department <ChevronRight size={13} /> {title}
        </div>
        <h1>{title}</h1>
        <p>{description}</p>
      </div>
      {actions && <div className="page-actions">{actions}</div>}
    </div>
  );
}

function SearchBox({
  value,
  onChange,
  placeholder = "Search",
}: {
  value: string;
  onChange: (v: string) => void;
  placeholder?: string;
}) {
  return (
    <label className="search">
      <Search size={17} />
      <input value={value} onChange={(e) => onChange(e.target.value)} placeholder={placeholder} />
    </label>
  );
}

function StatCard({
  label,
  value,
  note,
  icon: Icon,
  tone = "blue",
}: {
  label: string;
  value: string;
  note: string;
  icon: React.ElementType;
  tone?: string;
}) {
  return (
    <Card className="stat-card">
      <div className={`stat-icon tone-${tone}`}>
        <Icon size={19} />
      </div>
      <div className="stat-copy">
        <span>{label}</span>
        <strong>{value}</strong>
        <small>{note}</small>
      </div>
    </Card>
  );
}

function TrendChart() {
  return (
    <div className="chart-wrap">
      <div className="chart-axis">
        <span>100%</span>
        <span>75%</span>
        <span>50%</span>
        <span>25%</span>
      </div>
      <svg viewBox="0 0 700 190" preserveAspectRatio="none" aria-label="Attendance trend chart">
        <defs>
          <linearGradient id="fill" x1="0" x2="0" y1="0" y2="1">
            <stop offset="0%" stopColor="#2563eb" stopOpacity=".18" />
            <stop offset="100%" stopColor="#2563eb" stopOpacity="0" />
          </linearGradient>
        </defs>
        <g className="grid-lines">
          <line x1="0" x2="700" y1="20" y2="20" />
          <line x1="0" x2="700" y1="70" y2="70" />
          <line x1="0" x2="700" y1="120" y2="120" />
          <line x1="0" x2="700" y1="170" y2="170" />
        </g>
        <path
          d="M0 142 C70 138 90 98 155 110 S245 130 310 76 S415 96 470 60 S590 82 700 38 L700 190 L0 190Z"
          fill="url(#fill)"
        />
        <path
          d="M0 142 C70 138 90 98 155 110 S245 130 310 76 S415 96 470 60 S590 82 700 38"
          fill="none"
          stroke="#2563eb"
          strokeWidth="3"
        />
        {[
          ["0", "142"],
          ["155", "110"],
          ["310", "76"],
          ["470", "60"],
          ["700", "38"],
        ].map(([cx, cy]) => (
          <circle key={cx} cx={cx} cy={cy} r="4.5" fill="#fff" stroke="#2563eb" strokeWidth="3" />
        ))}
      </svg>
      <div className="chart-labels">
        <span>Aug</span>
        <span>Sep</span>
        <span>Oct</span>
        <span>Nov</span>
        <span>Dec</span>
      </div>
    </div>
  );
}

function MiniBars() {
  const bars = [72, 88, 65, 91, 83, 76];
  return (
    <div className="mini-bars">
      {bars.map((h, i) => (
        <div className="bar-column" key={i}>
          <div className="bar" style={{ height: `${h}%` }} />
          <span>{["IE 1", "ASG", "Quiz", "Prac", "Sem", "Proj"][i]}</span>
        </div>
      ))}
    </div>
  );
}

function FilterBar({ search, setSearch }: { search: string; setSearch: (s: string) => void }) {
  return (
    <div className="filter-bar">
      <SearchBox value={search} onChange={setSearch} placeholder="Search records..." />
      <select>
        <option>Semester 5 · 2026–27</option>
        <option>Semester 4 · 2025–26</option>
      </select>
      <select>
        <option>All statuses</option>
        <option>Draft</option>
        <option>Submitted</option>
        <option>Approved & Locked</option>
      </select>
      <button className="icon-btn">
        <SlidersHorizontal size={17} /> Filters
      </button>
    </div>
  );
}

function ProfessorDashboard({
  go,
  liveLogs,
}: {
  go: (p: string) => void;
  liveLogs?: string[][];
}) {
  const totalStudents = students.length;
  const totalSessions = sessions.length;
  const totalPeriods = sessions.reduce((sum, s) => sum + s.periods, 0);
  const avgAttendance =
    totalStudents > 0
      ? `${(students.reduce((sum, s) => sum + s.attendance, 0) / totalStudents).toFixed(1)}%`
      : "—";
  const avgScore =
    totalStudents > 0
      ? `${(students.reduce((sum, s) => sum + s.score, 0) / totalStudents).toFixed(1)}%`
      : "—";
  const pendingSessions = sessions.filter(
    (s) => s.status === "Submitted" || s.status === "Under Review",
  );
  const publishedAssessments = assessments.filter(
    (a) => a.status === "Published" || a.status === "Locked",
  );
  const draftAssessments = assessments.filter((a) => a.status === "Draft").length;
  const needAttention = students.filter((s) => s.attendance < 75).length;

  return (
    <>
      <PageTitle
        title="Academic overview"
        description="Semester 5 · Computer Science · Academic year 2026–27"
        actions={
          <>
            <Button variant="secondary" onClick={() => go("reports")}>
              <Download size={16} /> Download report
            </Button>
            <Button onClick={() => go("attendance")}>
              <Plus size={16} /> New session
            </Button>
          </>
        }
      />
      <div className="stats-grid">
        <StatCard
          label="Total students"
          value={String(totalStudents)}
          note={totalStudents > 0 ? "Synced with Supabase" : "Import Excel to add"}
          icon={Users}
        />
        <StatCard
          label="Classes conducted"
          value={String(totalSessions)}
          note={totalSessions > 0 ? "Recorded sessions" : "No sessions yet"}
          icon={Calendar}
          tone="violet"
        />
        <StatCard
          label="Total CS periods"
          value={String(totalPeriods)}
          note="Logged across sessions"
          icon={Clock3}
          tone="cyan"
        />
        <StatCard
          label="Average attendance"
          value={avgAttendance}
          note={totalStudents > 0 ? "Live average" : "No data yet"}
          icon={TrendingUp}
          tone="green"
        />
        <StatCard
          label="Pending approvals"
          value={String(pendingSessions.length)}
          note={pendingSessions.length > 0 ? "Awaiting review" : "All caught up"}
          icon={AlertCircle}
          tone="amber"
        />
        <StatCard
          label="Published assessments"
          value={String(publishedAssessments.length)}
          note={`${draftAssessments} drafts in progress`}
          icon={BookOpen}
          tone="blue"
        />
      </div>
      <div className="dashboard-grid">
        <Card
          title="Attendance trend"
          className="span-2"
          action={
            <select className="small-select">
              <option>Last 5 months</option>
            </select>
          }
        >
          {totalSessions > 0 ? (
            <TrendChart />
          ) : (
            <div className="empty-state" style={{ padding: "32px 16px" }}>
              <BarChart3 size={30} />
              <h3>No attendance trend yet</h3>
              <p>Submit attendance sessions to visualize trends here.</p>
            </div>
          )}
        </Card>
        <Card title="Quick actions">
          <div className="quick-grid">
            {[
              [ClipboardCheck, "Create session", "attendance"],
              [ShieldCheck, "Review attendance", "review"],
              [BookOpen, "Create assessment", "create-assessment"],
              [Users, "Add student", "students"],
              [Upload, "Import Excel", "import"],
              [Download, "Download reports", "reports"],
            ].map(([Icon, label, page]) => (
              <button key={String(label)} onClick={() => go(String(page))}>
                <span>
                  <Icon size={17} />
                </span>
                {String(label)}
                <ChevronRight size={15} />
              </button>
            ))}
          </div>
        </Card>
        <Card
          title="Pending approvals"
          className="span-2"
          action={
            <button className="link" onClick={() => go("attendance")}>
              View all <ArrowRight size={14} />
            </button>
          }
        >
          <div className="compact-list">
            {pendingSessions.length === 0 ? (
              <div className="empty-state" style={{ padding: "24px 16px" }}>
                <CheckCircle2 size={26} />
                <p>No pending attendance approvals.</p>
              </div>
            ) : (
              pendingSessions.slice(0, 3).map((s) => (
                <button key={s.date} onClick={() => go("review")}>
                  <span className="date-tile">
                    <b>{s.date.split(" ")[0]}</b>
                    {s.date.split(" ")[1] || ""}
                  </span>
                  <span className="grow">
                    <strong>{s.date}</strong>
                    <small>
                      {s.periods} CS periods · Submitted by {s.by}
                    </small>
                  </span>
                  <Badge>{s.status}</Badge>
                  <ChevronRight size={16} />
                </button>
              ))
            )}
          </div>
        </Card>
        <Card
          title="Class performance"
          action={
            <button className="link" onClick={() => go("performance")}>
              Full analysis <ArrowRight size={14} />
            </button>
          }
        >
          {totalStudents > 0 ? (
            <MiniBars />
          ) : (
            <div className="empty-state" style={{ padding: "24px 16px" }}>
              <TrendingUp size={26} />
              <p>No performance data yet.</p>
            </div>
          )}
          <div className="performance-foot">
            <span>
              <b>{avgScore}</b> Class average
            </span>
            <span>
              <b>{needAttention}</b> Need attention
            </span>
          </div>
        </Card>
        <Card title="Recent activity" className="span-3">
          {liveLogs && liveLogs.length > 0 ? (
            <div className="activity-row">
              {liveLogs.slice(0, 4).map((l, idx) => (
                <div key={`${l[1]}-${l[2]}-${idx}`}>
                  <span className="activity-icon tone-blue">
                    <History size={16} />
                  </span>
                  <p>
                    <strong>{l[1]}</strong>
                    <small>{l[4]}</small>
                  </p>
                  <time>{l[3]}</time>
                </div>
              ))}
            </div>
          ) : (
            <div className="empty-state" style={{ padding: "24px 16px" }}>
              <Activity size={26} />
              <p>No recent activity recorded yet.</p>
            </div>
          )}
        </Card>
      </div>
    </>
  );
}

function AttendanceList({ go }: { go: (p: string) => void }) {
  const [search, setSearch] = useState("");
  const rows = sessions.filter((s) =>
    `${s.date} ${s.by}`.toLowerCase().includes(search.toLowerCase()),
  );
  return (
    <>
      <PageTitle
        title="Attendance management"
        description="Review, approve and audit classroom attendance sessions."
        actions={
          <Button onClick={() => go("review")}>
            <Plus size={16} /> Create attendance session
          </Button>
        }
      />
      <Card>
        <FilterBar search={search} setSearch={setSearch} />
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Date</th>
                <th>CS periods</th>
                <th>Submitted by</th>
                <th>Students</th>
                <th>Submission time</th>
                <th>Status</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {rows.map((s) => (
                <tr key={s.date}>
                  <td>
                    <strong>{s.date}</strong>
                  </td>
                  <td>{s.periods} periods</td>
                  <td>
                    <span className="person">
                      <i>
                        {s.by
                          .split(" ")
                          .map((n) => n[0])
                          .join("")}
                      </i>
                      {s.by}
                    </span>
                  </td>
                  <td>{s.total}</td>
                  <td>{s.time}</td>
                  <td>
                    <Badge>{s.status}</Badge>
                  </td>
                  <td>
                    <button className="table-action" onClick={() => go("review")}>
                      Review <ChevronRight size={15} />
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <Pagination total={rows.length} />
      </Card>
    </>
  );
}

function AttendanceReview({
  go,
  notify,
}: {
  go: (p: string) => void;
  notify: (s: string) => void;
}) {
  const [confirm, setConfirm] = useState(false);
  const [locked, setLocked] = useState(false);
  const [search, setSearch] = useState("");
  const data = students.filter((s) =>
    `${s.roll} ${s.name}`.toLowerCase().includes(search.toLowerCase()),
  );
  const lock = () => {
    setConfirm(false);
    setLocked(true);
    notify("Attendance approved and permanently locked");
  };
  return (
    <>
      <button className="back-link" onClick={() => go("attendance")}>
        <ArrowLeft size={16} /> Back to attendance
      </button>
      <PageTitle
        title="Attendance review"
        description="Review period-wise attendance submission before approving."
        actions={<Badge>{locked ? "Approved & Locked" : "Under Review"}</Badge>}
      />
      {locked && (
        <div className="lock-banner">
          <span>
            <Lock size={20} />
          </span>
          <div>
            <strong>This attendance session is permanently locked</strong>
            <p>
              Approved and locked. Attendance is now read-only.
            </p>
          </div>
          <Badge>Lock verified</Badge>
        </div>
      )}
      <div className="review-stats">
        <Card>
          <span>Total entries</span>
          <b>126</b>
          <small>{students.length} students × 3 periods</small>
        </Card>
        <Card>
          <span>Present entries</span>
          <b>113</b>
          <small className="success">89.7% attendance</small>
        </Card>
        <Card>
          <span>Absent entries</span>
          <b>13</b>
          <small>Across all periods</small>
        </Card>
        <Card>
          <span>Missing entries</span>
          <b>0</b>
          <small className="success">
            <Check size={13} /> Complete
          </small>
        </Card>
      </div>
      <Card>
        <div className="filter-bar">
          <SearchBox value={search} onChange={setSearch} placeholder="Search student..." />
          <select>
            <option>All periods</option>
            <option>Period 1</option>
            <option>Period 2</option>
            <option>Period 3</option>
          </select>
          <Button
            variant="secondary"
            onClick={() => notify("Attendance_15-Dec-2026.xlsx exported")}
          >
            <Download size={16} /> Export Excel
          </Button>
        </div>
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Roll number</th>
                <th>Student name</th>
                <th>Period 1</th>
                <th>Period 2</th>
                <th>Period 3</th>
                <th>Total present</th>
                <th>Attendance</th>
              </tr>
            </thead>
            <tbody>
              {data.map((s, i) => (
                <tr key={s.roll}>
                  <td>
                    <strong>{s.roll}</strong>
                  </td>
                  <td>{s.name}</td>
                  {[0, 1, 2].map((p) => (
                    <td key={p}>
                      <span className={`attendance-dot ${i === 4 && p === 1 ? "absent" : ""}`}>
                        {i === 4 && p === 1 ? <X size={14} /> : <Check size={14} />}{" "}
                        {i === 4 && p === 1 ? "Absent" : "Present"}
                      </span>
                    </td>
                  ))}
                  <td>{i === 4 ? "2 / 3" : "3 / 3"}</td>
                  <td>
                    <strong>{i === 4 ? "66.7%" : "100%"}</strong>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        {!locked && (
          <div className="review-actions">
            <Button
              variant="secondary"
              onClick={() => notify("Session returned for correction")}
            >
              <RefreshCw size={16} /> Return for correction
            </Button>
            <Button onClick={() => setConfirm(true)}>
              <Lock size={16} /> Confirm & lock attendance
            </Button>
          </div>
        )}
      </Card>
      {confirm && (
        <Modal
          title="Permanently lock attendance"
          onClose={() => setConfirm(false)}
          icon={<Lock size={22} />}
        >
          <p>
            You are approving attendance for <strong>15 December 2026</strong>. Once confirmed, this
            session becomes read-only and cannot be changed through normal operations.
          </p>
          <div className="modal-warning">
            <AlertCircle size={18} />
            <span>
              Please verify all 126 entries before continuing. This action will be recorded in the
              audit log.
            </span>
          </div>
          <div className="modal-actions">
            <Button variant="secondary" onClick={() => setConfirm(false)}>
              Cancel
            </Button>
            <Button onClick={lock}>
              <Lock size={16} /> Approve & permanently lock
            </Button>
          </div>
        </Modal>
      )}
    </>
  );
}

function AssessmentList({ go }: { go: (p: string) => void }) {
  const [search, setSearch] = useState("");
  return (
    <>
      <PageTitle
        title="Internal assessments"
        description="Create, evaluate, publish and lock academic assessments."
        actions={
          <Button onClick={() => go("create-assessment")}>
            <Plus size={16} /> Create assessment
          </Button>
        }
      />
      <div className="assessment-summary">
        <Card>
          <span>All assessments</span>
          <b>{assessments.length}</b>
        </Card>
        <Card>
          <span>Drafts</span>
          <b>{assessments.filter((a) => a.status === "Draft").length}</b>
        </Card>
        <Card>
          <span>Published</span>
          <b>{assessments.filter((a) => a.status === "Published").length}</b>
        </Card>
        <Card>
          <span>Locked</span>
          <b>{assessments.filter((a) => a.status === "Locked").length}</b>
        </Card>
      </div>
      <Card>
        <FilterBar search={search} setSearch={setSearch} />
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Assessment</th>
                <th>Category</th>
                <th>Date</th>
                <th>Maximum marks</th>
                <th>Evaluated</th>
                <th>Status</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {assessments
                .filter((a) => a.name.toLowerCase().includes(search.toLowerCase()))
                .map((a) => (
                  <tr key={a.name}>
                    <td>
                      <strong>{a.name}</strong>
                    </td>
                    <td>{a.category}</td>
                    <td>{a.date}</td>
                    <td>{a.max}</td>
                    <td>{a.evaluated} / 42</td>
                    <td>
                      <Badge>{a.status}</Badge>
                    </td>
                    <td>
                      <button className="table-action" onClick={() => go("marks")}>
                        {a.evaluated ? "Open marks" : "Start entry"} <ChevronRight size={15} />
                      </button>
                    </td>
                  </tr>
                ))}
            </tbody>
          </table>
        </div>
        <Pagination
          total={
            assessments.filter((a) => a.name.toLowerCase().includes(search.toLowerCase())).length
          }
        />
      </Card>
    </>
  );
}

function CreateAssessment({
  go,
  notify,
  userProfile,
  onCreated,
}: {
  go: (p: string) => void;
  notify: (s: string) => void;
  userProfile?: ProfileRow | null;
  onCreated?: () => Promise<void>;
}) {
  const [name, setName] = useState("");
  const [category, setCategory] = useState("Internal Examination");
  const [assessmentDate, setAssessmentDate] = useState("2026-12-19");
  const [maxMarks, setMaxMarks] = useState("30");
  const [instructions, setInstructions] = useState("");
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState(false);
  const next = async () => {
    if (!name.trim()) {
      setError(true);
      return;
    }
    if (supabase && userProfile) {
      setSaving(true);
      try {
        await createAssessmentRecord({
          name: name.trim(),
          category,
          assessment_date: assessmentDate,
          max_marks: Number(maxMarks) || 30,
          instructions: instructions.trim() || undefined,
          status: "Draft",
          created_by: userProfile.id,
        });
        await appendAuditLog({
          actor_id: userProfile.id,
          actor_name: userProfile.full_name,
          action: "Created assessment",
          record_affected: name.trim(),
          summary: `${category} (${maxMarks} marks) saved as draft`,
        });
        await onCreated?.();
        notify("Assessment draft saved to Supabase");
      } catch (err) {
        notify(err instanceof Error ? err.message : "Could not save assessment");
        setSaving(false);
        return;
      }
      setSaving(false);
    } else {
      notify("Assessment draft created");
    }
    go("marks");
  };
  return (
    <>
      <button className="back-link" onClick={() => go("assessments")}>
        <ArrowLeft size={16} /> Back to assessments
      </button>
      <PageTitle
        title="Create assessment"
        description="Configure the assessment details and continue to student marks entry."
      />
      <div className="form-layout">
        <Card title="Assessment details">
          <div className="form-grid">
            <label className={error ? "field-error" : ""}>
              <span>Assessment name *</span>
              <input
                value={name}
                onChange={(e) => {
                  setName(e.target.value);
                  setError(false);
                }}
                placeholder="e.g. Internal Examination 2"
              />
              {error && <small>Please enter an assessment name.</small>}
            </label>
            <label>
              <span>Category *</span>
              <select value={category} onChange={(e) => setCategory(e.target.value)}>
                <option>Internal Examination</option>
                <option>Assignment</option>
                <option>Practical</option>
                <option>Seminar</option>
                <option>Quiz</option>
              </select>
            </label>
            <label>
              <span>Assessment date *</span>
              <input
                type="date"
                value={assessmentDate}
                onChange={(e) => setAssessmentDate(e.target.value)}
              />
            </label>
            <label>
              <span>Academic term *</span>
              <select>
                <option>Semester 5 · 2026–27</option>
              </select>
            </label>
            <label>
              <span>Maximum marks *</span>
              <input
                type="number"
                value={maxMarks}
                onChange={(e) => setMaxMarks(e.target.value)}
              />
            </label>
            <label>
              <span>Weightage (%)</span>
              <input type="number" defaultValue="20" />
            </label>
            <label className="full">
              <span>Description / instructions</span>
              <textarea
                rows={4}
                value={instructions}
                onChange={(e) => setInstructions(e.target.value)}
                placeholder="Add instructions or grading notes for this assessment..."
              />
            </label>
          </div>
          <div className="form-actions">
            <Button variant="secondary" disabled={saving} onClick={() => void next()}>
              Save draft
            </Button>
            <Button disabled={saving} onClick={() => void next()}>
              {saving ? "Saving..." : "Create & enter marks"} <ArrowRight size={16} />
            </Button>
          </div>
        </Card>
        <Card title="Publishing workflow" className="side-guide">
          <div className="workflow-step active">
            <b>1</b>
            <div>
              <strong>Configure</strong>
              <span>Set details and grading criteria</span>
            </div>
          </div>
          <div className="workflow-step">
            <b>2</b>
            <div>
              <strong>Enter marks</strong>
              <span>Evaluate all enrolled students</span>
            </div>
          </div>
          <div className="workflow-step">
            <b>3</b>
            <div>
              <strong>Publish</strong>
              <span>Make results visible to enumerators</span>
            </div>
          </div>
          <div className="workflow-step">
            <b>4</b>
            <div>
              <strong>Lock</strong>
              <span>Make results permanently read-only</span>
            </div>
          </div>
          <div className="info-note">
            <ShieldCheck size={18} />
            <p>Results remain private until you explicitly publish them.</p>
          </div>
        </Card>
      </div>
    </>
  );
}

function MarksEntry({ go, notify }: { go: (p: string) => void; notify: (s: string) => void }) {
  const [published, setPublished] = useState(false);
  const [locked, setLocked] = useState(false);
  const [search, setSearch] = useState("");
  const [marks, setMarks] = useState<Record<string, string>>({
    CS001: "26",
    CS002: "28",
    CS003: "24",
    CS004: "31",
    CS005: "19",
    CS006: "29",
    CS007: "25",
  });
  return (
    <>
      <button className="back-link" onClick={() => go("assessments")}>
        <ArrowLeft size={16} /> Back to assessments
      </button>
      <PageTitle
        title="Internal Examination 2"
        description="Internal Examination · 30 marks · 19 December 2026"
        actions={<Badge>{locked ? "Locked" : published ? "Published" : "Draft"}</Badge>}
      />
      {published && (
        <div className={`publish-banner ${locked ? "locked" : ""}`}>
          <span>{locked ? <Lock size={19} /> : <CheckCircle2 size={19} />}</span>
          <div>
            <strong>{locked ? "Assessment is permanently locked" : "Marks are published"}</strong>
            <p>
              {locked
                ? "Published results are now read-only."
                : "Enumerators can now view these results. You can lock them after final verification."}
            </p>
          </div>
        </div>
      )}
      <Card>
        <div className="filter-bar">
          <SearchBox value={search} onChange={setSearch} placeholder="Search student..." />
          <button className="icon-btn" onClick={() => notify("Bulk entry mode enabled")}>
            <FileSpreadsheet size={17} /> Bulk marks entry
          </button>
          <Button
            variant="secondary"
            onClick={() => notify("Internal_Examination_2.xlsx exported")}
          >
            <Download size={16} /> Excel
          </Button>
        </div>
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Roll number</th>
                <th>Student name</th>
                <th>Marks obtained</th>
                <th>Maximum</th>
                <th>Remarks</th>
              </tr>
            </thead>
            <tbody>
              {students
                .filter((s) => `${s.roll} ${s.name}`.toLowerCase().includes(search.toLowerCase()))
                .map((s) => {
                  const invalid = Number(marks[s.roll]) > 30;
                  return (
                    <tr key={s.roll}>
                      <td>
                        <strong>{s.roll}</strong>
                      </td>
                      <td>{s.name}</td>
                      <td>
                        <div className="marks-field">
                          <input
                            disabled={locked}
                            className={invalid ? "invalid" : ""}
                            value={marks[s.roll] ?? ""}
                            onChange={(e) => setMarks({ ...marks, [s.roll]: e.target.value })}
                          />
                          {invalid && <span>Maximum is 30</span>}
                        </div>
                      </td>
                      <td>30</td>
                      <td>
                        <input
                          disabled={locked}
                          className="remark-input"
                          defaultValue={
                            invalid ? "Verify marks" : s.score > 90 ? "Excellent work" : ""
                          }
                          placeholder="Optional remark"
                        />
                      </td>
                    </tr>
                  );
                })}
            </tbody>
          </table>
        </div>
        <div className="review-actions">
          <span className="missing-note">
            <AlertCircle size={15} /> 0 missing · 1 validation issue
          </span>
          <div>
            <Button
              variant="secondary"
              disabled={locked}
              onClick={() => notify("Marks saved as draft")}
            >
              Save draft
            </Button>
            {!published ? (
              <Button
                onClick={() => {
                  setPublished(true);
                  notify("Marks published to enumerators");
                }}
                disabled={Object.values(marks).some((m) => Number(m) > 30)}
              >
                Publish marks
              </Button>
            ) : (
              <Button
                disabled={locked}
                onClick={() => {
                  setLocked(true);
                  notify("Assessment permanently locked");
                }}
              >
                <Lock size={16} /> Lock assessment
              </Button>
            )}
          </div>
        </div>
      </Card>
    </>
  );
}

function StudentList({ go }: { go: (p: string) => void }) {
  const [search, setSearch] = useState("");
  return (
    <>
      <PageTitle
        title="Student management"
        description="Manage enrolled students, contact details and academic records."
        actions={
          <>
            <Button variant="secondary" onClick={() => go("import")}>
              <Import size={16} /> Import Excel
            </Button>
            <Button>
              <Plus size={16} /> Add student
            </Button>
          </>
        }
      />
      <Card>
        <div className="filter-bar">
          <SearchBox
            value={search}
            onChange={setSearch}
            placeholder="Search by name, roll number or email..."
          />
          <select>
            <option>All academic statuses</option>
            <option>Good standing</option>
            <option>Needs attention</option>
          </select>
          <Button variant="secondary">
            <Download size={16} /> Export Excel
          </Button>
        </div>
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Roll number</th>
                <th>Student</th>
                <th>Email</th>
                <th>Attendance</th>
                <th>Academic status</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {students
                .filter((s) =>
                  `${s.name} ${s.roll} ${s.email}`.toLowerCase().includes(search.toLowerCase()),
                )
                .map((s) => (
                  <tr key={s.roll}>
                    <td>
                      <strong>{s.roll}</strong>
                    </td>
                    <td>
                      <span className="person">
                        <i>
                          {s.name
                            .split(" ")
                            .map((n) => n[0])
                            .join("")}
                        </i>
                        <strong>{s.name}</strong>
                      </span>
                    </td>
                    <td>{s.email}</td>
                    <td>
                      <span className="progress-cell">
                        <span>
                          <i style={{ width: `${s.attendance}%` }} />
                        </span>
                        <b>{s.attendance}%</b>
                      </span>
                    </td>
                    <td>
                      <Badge tone={s.attendance < 75 ? "amber" : "green"}>
                        {s.attendance < 75 ? "Needs attention" : "Good standing"}
                      </Badge>
                    </td>
                    <td>
                      <button className="table-action" onClick={() => go("profile")}>
                        View profile <ChevronRight size={15} />
                      </button>
                    </td>
                  </tr>
                ))}
            </tbody>
          </table>
        </div>
        <Pagination
          total={
            students.filter((s) =>
              `${s.name} ${s.roll} ${s.email}`.toLowerCase().includes(search.toLowerCase()),
            ).length
          }
        />
      </Card>
    </>
  );
}

function StudentProfile({ go }: { go: (p: string) => void }) {
  const [tab, setTab] = useState("Overview");
  const student = students[0];
  if (!student) {
    return (
      <>
        <button className="back-link" onClick={() => go("students")}>
          <ArrowLeft size={16} /> Back to students
        </button>
        <Card>
          <div className="empty-state">
            <Users size={34} />
            <h3>No student records yet</h3>
            <p>Import students using Excel or CSV to view individual profiles.</p>
            <Button onClick={() => go("import")}>
              <Upload size={16} /> Import Excel
            </Button>
          </div>
        </Card>
      </>
    );
  }
  const initials = student.name
    .split(" ")
    .slice(0, 2)
    .map((n) => n[0])
    .join("")
    .toUpperCase();
  return (
    <>
      <button className="back-link" onClick={() => go("students")}>
        <ArrowLeft size={16} /> Back to students
      </button>
      <div className="profile-header">
        <div className="profile-avatar">{initials}</div>
        <div>
          <div className="breadcrumbs">Student profile · {student.roll}</div>
          <h1>{student.name}</h1>
          <p>
            Computer Science · Semester 5 · <Badge>Active</Badge>
          </p>
        </div>
        <div className="profile-contact">
          <span>
            <Mail size={15} /> {student.email}
          </span>
        </div>
      </div>
      <div className="tabs">
        {["Overview", "Attendance", "Internal marks", "Academic performance"].map((t) => (
          <button className={tab === t ? "active" : ""} onClick={() => setTab(t)} key={t}>
            {t}
          </button>
        ))}
      </div>
      {tab === "Overview" && (
        <div className="profile-grid">
          <Card title="Academic snapshot" className="span-2">
            <div className="snapshot-grid">
              <div>
                <span>Overall attendance</span>
                <b>{student.attendance}%</b>
                <small>{student.attendance >= 75 ? "Good standing" : "Below threshold"}</small>
              </div>
              <div>
                <span>Assessment average</span>
                <b>{student.score}%</b>
                <small>Out of {students.length} students</small>
              </div>
              <div>
                <span>Assessments</span>
                <b>{assessments.length}</b>
                <small>Configured this term</small>
              </div>
            </div>
          </Card>
          <Card title="Student information">
            <dl className="detail-list">
              <div>
                <dt>Roll number</dt>
                <dd>{student.roll}</dd>
              </div>
              <div>
                <dt>Department</dt>
                <dd>Computer Science</dd>
              </div>
              <div>
                <dt>Academic status</dt>
                <dd>
                  <Badge>{student.attendance >= 75 ? "Good standing" : "Needs attention"}</Badge>
                </dd>
              </div>
            </dl>
          </Card>
        </div>
      )}
      {tab !== "Overview" && (
        <Card className="tab-content">
          <div className="empty-state">
            <BarChart3 size={34} />
            <h3>{tab}</h3>
            <p>
              Historical {tab.toLowerCase()} records for {student.name} will appear here once
              recorded.
            </p>
          </div>
        </Card>
      )}
    </>
  );
}

function ImportWorkflow({
  go,
  notify,
  userProfile,
  onImported,
}: {
  go: (p: string) => void;
  notify: (s: string) => void;
  userProfile?: ProfileRow | null;
  onImported?: () => Promise<void>;
}) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [step, setStep] = useState(1);
  const [fileName, setFileName] = useState("");
  const [fileSize, setFileSize] = useState("");
  const [importing, setImporting] = useState(false);
  const [dragActive, setDragActive] = useState(false);
  const [validRows, setValidRows] = useState<
    Array<{
      roll_number: string;
      full_name: string;
      email: string;
      department?: string;
      semester?: number;
      attendance_pct?: number;
      avg_score?: number;
      action: "Add" | "Update";
    }>
  >([]);
  const [issues, setIssues] = useState<
    Array<{ row: number; title: string; detail: string; kind: "Duplicate" | "Invalid" }>
  >([]);
  const [summary, setSummary] = useState({ total: 0, added: 0, updated: 0 });

  const normalizeKey = (k: string) => k.toLowerCase().replace(/[^a-z0-9]/g, "");
  const getCell = (obj: Record<string, unknown>, aliases: string[]) => {
    for (const [k, v] of Object.entries(obj)) {
      if (aliases.includes(normalizeKey(k))) {
        return String(v ?? "").trim();
      }
    }
    return "";
  };

  const downloadTemplate = () => {
    const ws = XLSX.utils.json_to_sheet([
      {
        roll_number: "CS001",
        student_name: "Student Full Name",
        email: "student@cusat.ac.in",
        department: "Computer Science",
        semester: 5,
        attendance_pct: 100,
        avg_score: 0,
      },
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Students");
    XLSX.writeFile(wb, "CUSAT_Student_Import_Template.xlsx");
    notify("CUSAT_Student_Import_Template.xlsx downloaded");
  };

  const processFile = async (file: File) => {
    try {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data, { type: "array" });
      const firstSheet = workbook.SheetNames[0];
      if (!firstSheet) {
        notify("No worksheet found in file");
        return;
      }
      const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(
        workbook.Sheets[firstSheet],
        { defval: "" },
      );
      if (rawRows.length === 0) {
        notify("The uploaded file has no data rows");
        return;
      }

      const existingRolls = new Set(students.map((s) => s.roll.toUpperCase()));
      const seenRolls = new Set<string>();
      const parsedValid: typeof validRows = [];
      const parsedIssues: typeof issues = [];
      const emailRe = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

      rawRows.forEach((raw, idx) => {
        const rowNum = idx + 2;
        const roll = getCell(raw, [
          "rollnumber",
          "rollno",
          "roll",
          "registernumber",
          "regno",
          "id",
        ]);
        const name = getCell(raw, [
          "studentname",
          "fullname",
          "name",
          "student",
        ]);
        const email = getCell(raw, ["email", "emailaddress", "mail"]);
        const department = getCell(raw, ["department", "dept"]) || "Computer Science";
        const semesterRaw = Number(getCell(raw, ["semester", "sem"]));
        const attRaw = getCell(raw, ["attendancepct", "attendance"]);
        const scoreRaw = getCell(raw, ["avgscore", "score", "marks"]);

        if (!roll) {
          parsedIssues.push({
            row: rowNum,
            title: `Row ${rowNum} · Missing roll number`,
            detail: "A roll number is required for every student.",
            kind: "Invalid",
          });
          return;
        }
        if (!name) {
          parsedIssues.push({
            row: rowNum,
            title: `Row ${rowNum} · Missing student name`,
            detail: `Roll number ${roll} has no name value.`,
            kind: "Invalid",
          });
          return;
        }
        if (!email || !emailRe.test(email)) {
          parsedIssues.push({
            row: rowNum,
            title: `Row ${rowNum} · Invalid email format`,
            detail: email ? `"${email}" is not a valid email address.` : "Email is required.",
            kind: "Invalid",
          });
          return;
        }
        const upperRoll = roll.toUpperCase();
        if (seenRolls.has(upperRoll)) {
          parsedIssues.push({
            row: rowNum,
            title: `Row ${rowNum} · Duplicate roll number ${roll}`,
            detail: "This roll number appeared earlier in the file and was skipped.",
            kind: "Duplicate",
          });
          return;
        }
        seenRolls.add(upperRoll);

        const attNum = attRaw !== "" ? Number(attRaw) : 100;
        const scoreNum = scoreRaw !== "" ? Number(scoreRaw) : 0;

        parsedValid.push({
          roll_number: roll,
          full_name: name,
          email: email.toLowerCase(),
          department,
          semester:
            Number.isFinite(semesterRaw) && semesterRaw >= 1 && semesterRaw <= 8
              ? Math.round(semesterRaw)
              : 5,
          attendance_pct:
            Number.isFinite(attNum) && attNum >= 0 && attNum <= 100 ? attNum : 100,
          avg_score:
            Number.isFinite(scoreNum) && scoreNum >= 0 && scoreNum <= 100 ? scoreNum : 0,
          action: existingRolls.has(upperRoll) ? "Update" : "Add",
        });
      });

      setFileName(file.name);
      setFileSize(`${(file.size / 1024).toFixed(1)} KB`);
      setValidRows(parsedValid);
      setIssues(parsedIssues);
      setStep(2);
    } catch (err) {
      notify(err instanceof Error ? err.message : "Could not read Excel/CSV file");
    }
  };

  const confirmImport = async () => {
    if (validRows.length === 0) return;
    setImporting(true);
    try {
      const added = validRows.filter((r) => r.action === "Add").length;
      const updated = validRows.filter((r) => r.action === "Update").length;
      if (supabase && userProfile) {
        await upsertStudents(validRows);
        await appendAuditLog({
          actor_id: userProfile.id,
          actor_name: userProfile.full_name,
          action: "Imported students",
          record_affected: fileName || "Student directory",
          summary: `${added} added, ${updated} updated from Excel/CSV upload`,
        });
        await onImported?.();
        notify(`${validRows.length} student records saved to Supabase`);
      } else {
        notify("Sign in with a Professor account to save imported records");
        setImporting(false);
        return;
      }
      setSummary({ total: validRows.length, added, updated });
      setStep(4);
    } catch (err) {
      notify(err instanceof Error ? err.message : "Import failed");
    } finally {
      setImporting(false);
    }
  };

  const addCount = validRows.filter((r) => r.action === "Add").length;
  const updateCount = validRows.filter((r) => r.action === "Update").length;

  return (
    <>
      <button className="back-link" onClick={() => go("students")}>
        <ArrowLeft size={16} /> Back to students
      </button>
      <PageTitle
        title="Import student records"
        description="Upload, validate and save student data from Excel (.xlsx / .xls) or CSV."
        actions={
          <Button variant="secondary" onClick={downloadTemplate}>
            <Download size={16} /> Sample template
          </Button>
        }
      />
      <div className="stepper">
        {["Upload file", "Validate data", "Review changes", "Import summary"].map((s, i) => (
          <div className={step > i ? "active" : ""} key={s}>
            <b>{step > i + 1 ? <Check size={14} /> : i + 1}</b>
            <span>{s}</span>
          </div>
        ))}
      </div>
      {step === 1 && (
        <Card className="upload-card">
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            style={{ display: "none" }}
            onChange={(e) => {
              const file = e.target.files?.[0];
              if (file) void processFile(file);
              e.target.value = "";
            }}
          />
          <div
            className="dropzone"
            style={dragActive ? { borderColor: "#2563eb", background: "#eff6ff" } : undefined}
            onClick={() => fileInputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              setDragActive(true);
            }}
            onDragLeave={() => setDragActive(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragActive(false);
              const file = e.dataTransfer.files?.[0];
              if (file) void processFile(file);
            }}
          >
            <span>
              <Upload size={26} />
            </span>
            <h3>Drop your Excel or CSV file here</h3>
            <p>or click to browse · Supports .xlsx, .xls, .csv</p>
            <Button
              onClick={(e?: React.MouseEvent) => {
                e?.stopPropagation();
                fileInputRef.current?.click();
              }}
            >
              Choose file
            </Button>
          </div>
          <div className="format-guide">
            <h3>Accepted column format</h3>
            <div className="column-chips">
              {[
                "roll_number *",
                "student_name *",
                "email *",
                "department",
                "semester",
                "attendance_pct",
                "avg_score",
              ].map((c) => (
                <code key={c}>{c}</code>
              ))}
            </div>
            <p>
              Required columns are marked with an asterisk. Download the sample template for the
              recommended structure.
            </p>
          </div>
        </Card>
      )}
      {step === 2 && (
        <Card>
          <div className="validation-head">
            <span className="file-icon">
              <FileSpreadsheet size={22} />
            </span>
            <div>
              <strong>{fileName}</strong>
              <small>
                {validRows.length + issues.length} rows · {fileSize} · Validation complete
              </small>
            </div>
            <Badge>{validRows.length > 0 ? "Ready to review" : "Fix errors"}</Badge>
          </div>
          <div className="import-stats">
            <div>
              <span>Valid records</span>
              <b>{validRows.length}</b>
            </div>
            <div>
              <span>New students</span>
              <b>{addCount}</b>
            </div>
            <div>
              <span>Records to update</span>
              <b>{updateCount}</b>
            </div>
            <div className="warn">
              <span>Needs attention</span>
              <b>{issues.length}</b>
            </div>
          </div>
          {issues.length > 0 && (
            <div className="validation-list">
              {issues.map((issue, idx) => (
                <div key={`${issue.row}-${idx}`}>
                  {issue.kind === "Duplicate" ? <AlertCircle size={17} /> : <X size={17} />}
                  <span>
                    <strong>{issue.title}</strong>
                    <small>{issue.detail}</small>
                  </span>
                  <Badge tone={issue.kind === "Duplicate" ? "amber" : "red"}>{issue.kind}</Badge>
                </div>
              ))}
            </div>
          )}
          <div className="form-actions">
            <Button variant="secondary" onClick={() => setStep(1)}>
              Choose another file
            </Button>
            <Button disabled={validRows.length === 0} onClick={() => setStep(3)}>
              Review {validRows.length} valid records <ArrowRight size={16} />
            </Button>
          </div>
        </Card>
      )}
      {step === 3 && (
        <Card title="Review proposed changes">
          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Roll number</th>
                  <th>Student name</th>
                  <th>Email</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {validRows.slice(0, 50).map((s) => (
                  <tr key={s.roll_number}>
                    <td>
                      <strong>{s.roll_number}</strong>
                    </td>
                    <td>{s.full_name}</td>
                    <td>{s.email}</td>
                    <td>
                      <Badge tone={s.action === "Add" ? "green" : "blue"}>{s.action}</Badge>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="form-actions">
            <Button variant="secondary" onClick={() => setStep(2)}>
              Back
            </Button>
            <Button disabled={importing} onClick={() => void confirmImport()}>
              {importing ? "Importing..." : `Confirm import (${validRows.length})`}
            </Button>
          </div>
        </Card>
      )}
      {step === 4 && (
        <Card className="success-state">
          <span>
            <Check size={34} />
          </span>
          <h2>Import completed successfully</h2>
          <p>
            {summary.total} valid records were saved to Supabase. {summary.added} students were
            added and {summary.updated} existing records were updated.
          </p>
          <div>
            <Button variant="secondary" onClick={() => setStep(1)}>
              Import another file
            </Button>
            <Button onClick={() => go("students")}>View student directory</Button>
          </div>
        </Card>
      )}
    </>
  );
}

function Performance() {
  const count = students.length;
  const avgScore =
    count > 0 ? `${(students.reduce((s, x) => s + x.score, 0) / count).toFixed(1)}%` : "—";
  const avgAtt =
    count > 0 ? `${(students.reduce((s, x) => s + x.attendance, 0) / count).toFixed(1)}%` : "—";
  const topScore =
    count > 0 ? `${Math.max(...students.map((s) => s.score)).toFixed(1)}%` : "—";
  const belowThreshold = students.filter((s) => s.attendance < 75).length;
  return (
    <>
      <PageTitle
        title="Academic performance"
        description="Class-level trends across attendance and internal assessments."
        actions={
          <Button variant="secondary">
            <Download size={16} /> Export analysis
          </Button>
        }
      />
      <div className="stats-grid four">
        <StatCard
          label="Class average"
          value={avgScore}
          note={count > 0 ? `Across ${count} students` : "No data yet"}
          icon={TrendingUp}
          tone="green"
        />
        <StatCard
          label="Top score"
          value={topScore}
          note={count > 0 ? "Highest recorded" : "No data yet"}
          icon={Sparkles}
          tone="violet"
        />
        <StatCard
          label="Attendance average"
          value={avgAtt}
          note="Target: 75%"
          icon={UserCheck}
        />
        <StatCard
          label="Below 75% attendance"
          value={String(belowThreshold)}
          note={belowThreshold > 0 ? "Students need attention" : "All on track"}
          icon={AlertCircle}
          tone="amber"
        />
      </div>
      <div className="dashboard-grid">
        <Card title="Assessment-wise performance" className="span-2">
          <MiniBars />
          <div className="legend">
            <span>
              <i className="blue" />
              Class average
            </span>
            <span>
              <i className="slate" />
              Pass threshold
            </span>
          </div>
        </Card>
        <Card title="Attendance distribution">
          <div className="donut">
            <div>
              <b>86%</b>
              <span>Average</span>
            </div>
          </div>
          <div className="donut-legend">
            <span>
              <i className="green" />
              90–100% <b>18</b>
            </span>
            <span>
              <i className="blue" />
              75–89% <b>19</b>
            </span>
            <span>
              <i className="amber" />
              Below 75% <b>5</b>
            </span>
          </div>
        </Card>
        <Card title="Performance trend" className="span-2">
          <TrendChart />
        </Card>
        <Card title="Students needing attention">
          <div className="attention-list">
            {students
              .filter((s) => s.attendance < 80)
              .map((s) => (
                <div key={s.roll}>
                  <span className="person">
                    <i>
                      {s.name
                        .split(" ")
                        .map((n) => n[0])
                        .join("")}
                    </i>
                    <span>
                      <strong>{s.name}</strong>
                      <small>{s.roll}</small>
                    </span>
                  </span>
                  <Badge tone="amber">{s.attendance}% attendance</Badge>
                </div>
              ))}
          </div>
        </Card>
      </div>
    </>
  );
}

function Reports({ notify }: { notify: (s: string) => void }) {
  const reports = [
    ["Attendance", "Complete Attendance Register", "Complete_Attendance_Register_Sem5.xlsx"],
    ["Attendance", "Monthly Attendance", "Attendance_December_2026.xlsx"],
    ["Attendance", "Period-wise Attendance", "Periodwise_Attendance_Sem5.xlsx"],
    ["Academic", "Internal Assessment Marks", "Internal_Marks_2026-27.xlsx"],
    ["Academic", "Overall Academic Summary", "Academic_Summary_Sem5.xlsx"],
    ["Student data", "Complete Student List", "CS_Student_List_2026.xlsx"],
  ];
  return (
    <>
      <PageTitle
        title="Reports & exports"
        description="Generate academic records in Excel, PDF or CSV format."
      />
      <Card title="Report filters">
        <div className="report-filters">
          <label>
            <span>Academic year</span>
            <select>
              <option>2026–27</option>
            </select>
          </label>
          <label>
            <span>Semester</span>
            <select>
              <option>Semester 5</option>
            </select>
          </label>
          <label>
            <span>Date range</span>
            <input type="text" defaultValue="01 Aug 2026 — 15 Dec 2026" />
          </label>
          <label>
            <span>Student</span>
            <select>
              <option>All students</option>
            </select>
          </label>
        </div>
      </Card>
      <div className="report-grid">
        {reports.map(([cat, name, file]) => (
          <Card key={name} className="report-card">
            <span className="report-icon">
              <FileBarChart size={20} />
            </span>
            <Badge tone="slate">{cat}</Badge>
            <h3>{name}</h3>
            <p>
              {cat === "Attendance"
                ? "Validated classroom attendance records with totals and percentage calculations."
                : "Consolidated academic records for the selected term."}
            </p>
            <div>
              <button onClick={() => notify(`${file} exported successfully`)}>
                <FileSpreadsheet size={16} /> Excel (.xlsx)
              </button>
              <button
                onClick={() => notify(`${file.replace(".xlsx", ".pdf")} exported successfully`)}
              >
                <Download size={16} /> PDF
              </button>
              <button className="more">
                <MoreHorizontal size={17} />
              </button>
            </div>
          </Card>
        ))}
      </div>
      <Card title="Download history">
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Filename</th>
                <th>Report type</th>
                <th>Generated by</th>
                <th>Date & time</th>
                <th>Format</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {[
                ["Attendance_December_2026.xlsx", "Monthly Attendance"],
                ["Internal_Marks_2026-27.xlsx", "Internal Assessment Marks"],
                ["CS_Student_List_2026.pdf", "Complete Student List"],
              ].map((r, i) => (
                <tr key={r[0]}>
                  <td>
                    <strong>{r[0]}</strong>
                  </td>
                  <td>{r[1]}</td>
                  <td>Professor</td>
                  <td>{14 - i} Dec 2026 · 04:20 PM</td>
                  <td>
                    <Badge tone="slate">{r[0].split(".")[1].toUpperCase()}</Badge>
                  </td>
                  <td>
                    <button className="icon-only" onClick={() => notify(`${r[0]} downloaded`)}>
                      <Download size={17} />
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </Card>
    </>
  );
}

function UserManagement({
  notify,
  userProfile,
}: {
  notify: (s: string) => void;
  userProfile?: ProfileRow | null;
}) {
  const [active, setActive] = useState<Record<string, boolean>>({});
  const users: string[][] = userProfile
    ? [
        [
          userProfile.full_name,
          userProfile.email,
          userProfile.title || userProfile.role,
          "Active session",
          userProfile.id,
        ],
      ]
    : [];
  return (
    <>
      <PageTitle
        title="User management"
        description="Manage professor and enumerator access to the academic portal."
        actions={
          <Button>
            <Plus size={16} /> Invite enumerator
          </Button>
        }
      />
      <div className="user-grid">
        {users.map((u) => {
          const isActive = u[4] === "m" || active[u[4]];
          return (
            <Card key={u[1]} className="user-card">
              <div className="user-top">
                <span className="large-avatar">
                  {u[0]
                    .split(" ")
                    .slice(-2)
                    .map((n) => n[0])
                    .join("")}
                </span>
                <button className="icon-only">
                  <MoreHorizontal size={18} />
                </button>
              </div>
              <h3>{u[0]}</h3>
              <p>{u[1]}</p>
              <div className="user-badges">
                <Badge tone={u[4] === "m" ? "blue" : "slate"}>{u[2]}</Badge>
                <Badge tone={isActive ? "green" : "red"}>{isActive ? "Active" : "Inactive"}</Badge>
              </div>
              <div className="last-active">
                <Clock3 size={14} /> Last active {u[3]}
              </div>
              {u[4] !== "m" && (
                <button
                  className={`status-toggle ${isActive ? "on" : ""}`}
                  onClick={() => {
                    setActive({ ...active, [u[4]]: !isActive });
                    notify(`${u[0]} ${isActive ? "deactivated" : "activated"}`);
                  }}
                >
                  <i />
                  <span>{isActive ? "Account enabled" : "Account disabled"}</span>
                </button>
              )}{" "}
              {u[4] === "m" && (
                <div className="master-note">
                  <ShieldCheck size={15} /> Master administrator account
                </div>
              )}
            </Card>
          );
        })}
      </div>
      <div className="security-note">
        <ShieldCheck size={19} />
        <div>
          <strong>Role security</strong>
          <p>
            Enumerators can mark attendance and view published results. They cannot modify students,
            assessments, roles or approved records.
          </p>
        </div>
      </div>
    </>
  );
}

function AuditLogs({ liveLogs }: { liveLogs?: string[][] }) {
  const [search, setSearch] = useState("");
  const baseRows = liveLogs ?? [];
  const rows = baseRows.filter((r) =>
    r.join(" ").toLowerCase().includes(search.trim().toLowerCase()),
  );
  return (
    <>
      <PageTitle
        title="Audit logs"
        description="A permanent history of administrative actions and record changes."
        actions={
          <Button variant="secondary">
            <Download size={16} /> Export audit log
          </Button>
        }
      />
      <Card>
        <div className="filter-bar">
          <SearchBox value={search} onChange={setSearch} placeholder="Search records..." />
          <select>
            <option>All users</option>
          </select>
          <select>
            <option>All actions</option>
          </select>
          <input type="date" defaultValue="2026-12-15" />
        </div>
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>User</th>
                <th>Action</th>
                <th>Record affected</th>
                <th>Date & time</th>
                <th>Change summary</th>
              </tr>
            </thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r[1] + r[2]}>
                  <td>
                    <span className="person">
                      <i>
                        {r[0]
                          .split(" ")
                          .map((n) => n[0])
                          .join("")}
                      </i>
                      {r[0]}
                    </span>
                  </td>
                  <td>
                    <strong>{r[1]}</strong>
                  </td>
                  <td>{r[2]}</td>
                  <td>{r[3]}</td>
                  <td className="summary-cell">{r[4]}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <Pagination total={rows.length} />
      </Card>
    </>
  );
}

function EnumeratorDashboard({
  go,
  userProfile,
}: {
  go: (p: string) => void;
  userProfile?: ProfileRow | null;
}) {
  const firstName = userProfile?.full_name?.split(" ")[0] || "Enumerator";
  const draftCount = sessions.filter((s) => s.status === "Draft").length;
  const approvedCount = sessions.filter((s) => s.status === "Approved & Locked").length;
  const publishedCount = assessments.filter(
    (a) => a.status === "Published" || a.status === "Locked",
  ).length;
  return (
    <>
      <PageTitle
        title={`Good day, ${firstName}`}
        description="Here’s your attendance workspace for Semester 5."
        actions={
          <Button onClick={() => go("mark")}>
            <ClipboardCheck size={16} /> Mark attendance
          </Button>
        }
      />
      <div className="stats-grid four">
        <StatCard
          label="Total students"
          value={String(students.length)}
          note="Computer Science · Semester 5"
          icon={Users}
        />
        <StatCard
          label="Draft sessions"
          value={String(draftCount)}
          note={draftCount > 0 ? "Pending submission" : "None pending"}
          icon={Clock3}
          tone="amber"
        />
        <StatCard
          label="Approved sessions"
          value={String(approvedCount)}
          note="This semester"
          icon={CheckCircle2}
          tone="green"
        />
        <StatCard
          label="Published assessments"
          value={String(publishedCount)}
          note="Visible results"
          icon={BookOpen}
          tone="violet"
        />
      </div>
      <div className="dashboard-grid">
        <Card
          title="Recent attendance sessions"
          className="span-2"
          action={
            <button className="link" onClick={() => go("history")}>
              View history <ArrowRight size={14} />
            </button>
          }
        >
          <div className="compact-list">
            {sessions.length === 0 ? (
              <div className="empty-state" style={{ padding: "24px 16px" }}>
                <Calendar size={26} />
                <p>No attendance sessions recorded yet.</p>
              </div>
            ) : (
              sessions.slice(0, 4).map((s) => (
                <button key={s.date} onClick={() => go("history")}>
                  <span className="date-tile">
                    <b>{s.date.split(" ")[0]}</b>
                    {s.date.split(" ")[1] || ""}
                  </span>
                  <span className="grow">
                    <strong>{s.date}</strong>
                    <small>
                      {s.periods} CS periods · {s.time}
                    </small>
                  </span>
                  <Badge>{s.status}</Badge>
                  <ChevronRight size={16} />
                </button>
              ))
            )}
          </div>
        </Card>
        <Card title="Today’s class">
          <div className="today-card">
            <span>
              <Calendar size={24} />
            </span>
            <h3>
              {new Date().toLocaleDateString("en-GB", {
                day: "2-digit",
                month: "long",
                year: "numeric",
              })}
            </h3>
            <p>Ready to mark attendance</p>
            <Button variant="secondary" onClick={() => go("mark")}>
              Mark attendance
            </Button>
          </div>
        </Card>
        <Card title="Recent activity" className="span-2">
          <div className="activity-row">
            {[
              [
                "Attendance submitted",
                "15 Dec · 3 periods",
                "42 minutes ago",
                ClipboardCheck,
                "blue",
              ],
              ["Results published", "Internal Examination 1", "Yesterday", BookOpen, "violet"],
              ["Attendance approved", "12 Dec · 2 periods", "Yesterday", CheckCircle2, "green"],
            ].map(([t, d, time, Icon, tone]) => (
              <div key={String(t)}>
                <span className={`activity-icon tone-${tone}`}>
                  <Icon size={16} />
                </span>
                <p>
                  <strong>{String(t)}</strong>
                  <small>{String(d)}</small>
                </p>
                <time>{String(time)}</time>
              </div>
            ))}
          </div>
        </Card>
        <Card title="Quick access">
          <div className="quick-grid single">
            {[
              [ClipboardCheck, "Mark attendance", "mark"],
              [History, "Attendance history", "history"],
              [BookOpen, "Published marks", "internal"],
              [Users, "Student directory", "directory"],
            ].map(([Icon, l, p]) => (
              <button key={String(l)} onClick={() => go(String(p))}>
                <span>
                  <Icon size={17} />
                </span>
                {String(l)}
                <ChevronRight size={15} />
              </button>
            ))}
          </div>
        </Card>
      </div>
    </>
  );
}

function MarkAttendance({
  notify,
  go,
  userProfile,
  onSaved,
}: {
  notify: (s: string) => void;
  go: (p: string) => void;
  userProfile?: ProfileRow | null;
  onSaved?: () => Promise<void>;
}) {
  const [step, setStep] = useState(1);
  const [sessionDate, setSessionDate] = useState("2026-12-16");
  const [periods, setPeriods] = useState(3);
  const [search, setSearch] = useState("");
  const [attendance, setAttendance] = useState<Record<string, boolean[]>>(() =>
    Object.fromEntries(students.map((s) => [s.roll, [true, true, true, true]])),
  );
  const [confirm, setConfirm] = useState(false);
  const toggle = (roll: string, p: number) =>
    setAttendance({ ...attendance, [roll]: attendance[roll].map((v, i) => (i === p ? !v : v)) });
  const filteredStudents = students.filter(
    (s) =>
      s.name.toLowerCase().includes(search.trim().toLowerCase()) ||
      s.roll.toLowerCase().includes(search.trim().toLowerCase()),
  );
  const submit = async () => {
    setConfirm(false);
    if (supabase && userProfile) {
      try {
        await saveAttendanceSession({
          session_date: sessionDate,
          periods,
          submitted_by: userProfile.id,
          submitted_by_name: userProfile.full_name,
          total_students: students.length,
          status: "Submitted",
        });
        await appendAuditLog({
          actor_id: userProfile.id,
          actor_name: userProfile.full_name,
          action: "Submitted attendance",
          record_affected: `Attendance · ${formatShortDate(sessionDate)}`,
          summary: `${students.length * periods} period entries submitted for review`,
        });
        await onSaved?.();
        notify("Attendance submitted to Supabase");
      } catch (err) {
        notify(err instanceof Error ? err.message : "Could not submit attendance");
        return;
      }
    } else {
      notify("Attendance submitted for review");
    }
    go("history");
  };
  return (
    <>
      <PageTitle
        title="Mark attendance"
        description="Create and submit period-wise classroom attendance."
      />
      <div className="stepper attendance-steps">
        {["Session details", "Mark attendance", "Review & submit"].map((s, i) => (
          <div className={step > i ? "active" : ""} key={s}>
            <b>{i + 1}</b>
            <span>{s}</span>
          </div>
        ))}
      </div>
      {step === 1 && (
        <div className="form-layout">
          <Card title="Class session details">
            <div className="form-grid">
              <label>
                <span>Class date</span>
                <input
                  type="date"
                  value={sessionDate}
                  onChange={(e) => setSessionDate(e.target.value)}
                />
              </label>
              <label>
                <span>Number of CS periods</span>
                <select value={periods} onChange={(e) => setPeriods(Number(e.target.value))}>
                  <option value="1">1 period</option>
                  <option value="2">2 periods</option>
                  <option value="3">3 periods</option>
                  <option value="4">4 periods</option>
                </select>
              </label>
            </div>
            <div className="availability">
              <CheckCircle2 size={18} />
              <div>
                <strong>No attendance session exists for this date</strong>
                <span>You can proceed to mark attendance for all {students.length} students.</span>
              </div>
            </div>
            <div className="form-actions">
              <span />
              <Button onClick={() => setStep(2)}>
                Continue to attendance <ArrowRight size={16} />
              </Button>
            </div>
          </Card>
          <Card title="Before you begin" className="side-guide">
            <ul className="checklist">
              <li>
                <Check size={15} />
                Confirm the class date and period count.
              </li>
              <li>
                <Check size={15} />
                All students default to Present.
              </li>
              <li>
                <Check size={15} />
                Review period totals before submitting.
              </li>
              <li>
                <Lock size={15} />
                Approved records cannot be edited.
              </li>
            </ul>
          </Card>
        </div>
      )}
      {step === 2 && (
        <Card>
          <div className="attendance-toolbar">
            <SearchBox value={search} onChange={setSearch} placeholder="Search student..." />
            <span className="period-summary">
              {Array.from({ length: periods }).map((_, i) => (
                <b key={i}>
                  P{i + 1}: {students.filter((s) => attendance[s.roll][i]).length} present
                </b>
              ))}
            </span>
            <Button
              variant="secondary"
              onClick={() =>
                setAttendance(Object.fromEntries(students.map((s) => [s.roll, [true, true, true]])))
              }
            >
              <Check size={15} /> All present
            </Button>
            <Button
              variant="secondary"
              onClick={() =>
                setAttendance(
                  Object.fromEntries(students.map((s) => [s.roll, [false, false, false]])),
                )
              }
            >
              <X size={15} /> All absent
            </Button>
          </div>
          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Roll number</th>
                  <th>Student</th>
                  {Array.from({ length: periods }).map((_, i) => (
                    <th key={i}>Period {i + 1}</th>
                  ))}
                  <th>Present</th>
                </tr>
              </thead>
              <tbody>
                {filteredStudents.map((s) => (
                  <tr key={s.roll}>
                    <td>
                      <strong>{s.roll}</strong>
                    </td>
                    <td>{s.name}</td>
                    {Array.from({ length: periods }).map((_, i) => (
                      <td key={i}>
                        <button
                          className={`toggle-attendance ${attendance[s.roll][i] ? "present" : "absent"}`}
                          onClick={() => toggle(s.roll, i)}
                        >
                          {attendance[s.roll][i] ? (
                            <>
                              <Check size={15} /> Present
                            </>
                          ) : (
                            <>
                              <X size={15} /> Absent
                            </>
                          )}
                        </button>
                      </td>
                    ))}
                    <td>
                      <strong>
                        {attendance[s.roll].slice(0, periods).filter(Boolean).length} / {periods}
                      </strong>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="review-actions">
            <Button variant="secondary" onClick={() => setStep(1)}>
              <ArrowLeft size={16} /> Back
            </Button>
            <Button onClick={() => setStep(3)}>
              Review attendance <ArrowRight size={16} />
            </Button>
          </div>
        </Card>
      )}
      {step === 3 && (
        <>
          <div className="review-stats">
            <Card>
              <span>Students</span>
              <b>42</b>
              <small>Complete class list</small>
            </Card>
            <Card>
              <span>Total present</span>
              <b>
                {
                  Object.values(attendance)
                    .flatMap((a) => a.slice(0, periods))
                    .filter(Boolean).length
                }
              </b>
              <small>Across {periods} periods</small>
            </Card>
            <Card>
              <span>Total absent</span>
              <b>
                {42 * periods -
                  Object.values(attendance)
                    .flatMap((a) => a.slice(0, periods))
                    .filter(Boolean).length}
              </b>
              <small>Across {periods} periods</small>
            </Card>
            <Card>
              <span>Completion</span>
              <b>100%</b>
              <small className="success">Ready to submit</small>
            </Card>
          </div>
          <Card title="Submission summary">
            <dl className="detail-list horizontal">
              <div>
                <dt>Class date</dt>
                <dd>16 December 2026</dd>
              </div>
              <div>
                <dt>CS periods</dt>
                <dd>{periods}</dd>
              </div>
              <div>
                <dt>Submitted by</dt>
                <dd>{userProfile?.full_name || "Enumerator"}</dd>
              </div>
              <div>
                <dt>Approval</dt>
                <dd>Department Professor</dd>
              </div>
            </dl>
            <div className="submit-note">
              <AlertCircle size={18} />
              <p>
                After submission, you cannot edit this session unless the professor returns it for
                correction.
              </p>
            </div>
            <div className="review-actions">
              <Button variant="secondary" onClick={() => setStep(2)}>
                Back to attendance
              </Button>
              <Button onClick={() => setConfirm(true)}>
                <ClipboardCheck size={16} /> Submit for approval
              </Button>
            </div>
          </Card>
        </>
      )}
      {confirm && (
        <Modal
          title="Submit attendance?"
          onClose={() => setConfirm(false)}
          icon={<ClipboardCheck size={22} />}
        >
          <p>
            This will submit attendance for <strong>{formatShortDate(sessionDate)}</strong> for
            review.
          </p>
          <div className="modal-actions">
            <Button variant="secondary" onClick={() => setConfirm(false)}>
              Cancel
            </Button>
            <Button onClick={submit}>Confirm submission</Button>
          </div>
        </Modal>
      )}
    </>
  );
}

function AttendanceHistory({ liveSessions }: { liveSessions?: typeof sessions }) {
  const [search, setSearch] = useState("");
  const baseSessions = liveSessions && liveSessions.length > 0 ? liveSessions : sessions;
  const rows = baseSessions.filter(
    (s) =>
      s.date.toLowerCase().includes(search.trim().toLowerCase()) ||
      s.by.toLowerCase().includes(search.trim().toLowerCase()) ||
      s.status.toLowerCase().includes(search.trim().toLowerCase()),
  );
  return (
    <>
      <PageTitle
        title="Attendance history"
        description="View your submitted, reviewed and approved attendance sessions."
      />
      <Card>
        <FilterBar search={search} setSearch={setSearch} />
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Date</th>
                <th>CS periods</th>
                <th>Submission status</th>
                <th>Submitted at</th>
                <th>Approval status</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {rows.map((s) => (
                <tr key={s.date}>
                  <td>
                    <strong>{s.date}</strong>
                  </td>
                  <td>{s.periods} periods</td>
                  <td>
                    <Badge tone={s.status === "Draft" ? "amber" : "blue"}>
                      {s.status === "Draft" ? "Draft" : "Submitted"}
                    </Badge>
                  </td>
                  <td>{s.time}</td>
                  <td>
                    <Badge>
                      {s.status === "Approved & Locked"
                        ? "Approved & Locked"
                        : s.status === "Draft"
                          ? "Not submitted"
                          : "Pending review"}
                    </Badge>
                  </td>
                  <td>
                    <button className="table-action">
                      View <ChevronRight size={15} />
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <Pagination total={rows.length} />
      </Card>
    </>
  );
}

function PublishedMarks() {
  const [selected, setSelected] = useState("Internal Examination 1");
  const assessment = assessments.find((a) => a.name === selected) || assessments[0];
  return (
    <>
      <PageTitle
        title="Published internal marks"
        description="View-only results published by the professor."
      />
      <div className="readonly-note">
        <ShieldCheck size={18} />
        <div>
          <strong>Published results are read-only</strong>
          <p>Only the professor can create, modify, publish or lock assessment marks.</p>
        </div>
      </div>
      <div className="marks-layout">
        <Card title="Assessments" className="assessment-nav">
          {assessments
            .filter((a) => a.status !== "Draft")
            .map((a) => (
              <button
                className={selected === a.name ? "active" : ""}
                onClick={() => setSelected(a.name)}
                key={a.name}
              >
                <span>
                  <strong>{a.name}</strong>
                  <small>
                    {a.category} · {a.max} marks
                  </small>
                </span>
                <Badge>{a.status}</Badge>
              </button>
            ))}
        </Card>
        <Card title={assessment.name} className="grow">
          <div className="assessment-meta">
            <span>{assessment.category}</span>
            <span>{assessment.date}</span>
            <span>Maximum: {assessment.max}</span>
          </div>
          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Roll number</th>
                  <th>Student name</th>
                  <th>Marks</th>
                  <th>Percentage</th>
                  <th>Result</th>
                </tr>
              </thead>
              <tbody>
                {students.map((s, i) => {
                  const mark = Math.round((s.score / 100) * assessment.max);
                  return (
                    <tr key={s.roll}>
                      <td>
                        <strong>{s.roll}</strong>
                      </td>
                      <td>{s.name}</td>
                      <td>
                        <strong>
                          {mark} / {assessment.max}
                        </strong>
                      </td>
                      <td>{Math.round((mark / assessment.max) * 100)}%</td>
                      <td>
                        <Badge tone={i === 4 ? "amber" : "green"}>
                          {i === 4 ? "Pass" : "Good standing"}
                        </Badge>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </Card>
      </div>
    </>
  );
}

function Directory() {
  const [search, setSearch] = useState("");
  return (
    <>
      <PageTitle
        title="Student directory"
        description="View student contact details and academic summaries."
      />
      <Card>
        <div className="filter-bar">
          <SearchBox value={search} onChange={setSearch} placeholder="Search students..." />
          <select>
            <option>All academic statuses</option>
          </select>
        </div>
        <div className="student-card-grid">
          {students
            .filter((s) => s.name.toLowerCase().includes(search.toLowerCase()))
            .map((s) => (
              <div className="student-mini" key={s.roll}>
                <span>
                  {s.name
                    .split(" ")
                    .map((n) => n[0])
                    .join("")}
                </span>
                <div>
                  <h3>{s.name}</h3>
                  <p>{s.roll} · B.Sc. CS</p>
                  <small>
                    <Mail size={13} />
                    {s.email}
                  </small>
                </div>
                <div>
                  <b>{s.attendance}%</b>
                  <small>Attendance</small>
                </div>
              </div>
            ))}
        </div>
      </Card>
    </>
  );
}

function MyAccount({ userProfile }: { userProfile?: ProfileRow | null }) {
  const displayName = userProfile?.full_name || "Account user";
  const displayEmail = userProfile?.email || "";
  const initials = displayName
    .split(" ")
    .slice(0, 2)
    .map((n) => n[0])
    .join("")
    .toUpperCase();
  return (
    <>
      <PageTitle
        title="My account"
        description="Manage your profile and notification preferences."
      />
      <div className="form-layout">
        <Card title="Profile information">
          <div className="account-profile">
            <span className="large-avatar">{initials}</span>
            <div>
              <h3>{displayName}</h3>
              <p>{userProfile?.title || "Enumerator"} · Active account</p>
            </div>
          </div>
          <div className="form-grid">
            <label>
              <span>Full name</span>
              <input defaultValue={displayName} />
            </label>
            <label>
              <span>Email address</span>
              <input defaultValue={displayEmail} disabled />
            </label>
            <label>
              <span>Role</span>
              <input disabled defaultValue="Enumerator 1" />
            </label>
            <label>
              <span>Department</span>
              <input disabled defaultValue="Computer Science" />
            </label>
          </div>
          <div className="form-actions">
            <span />
            <Button>Save changes</Button>
          </div>
        </Card>
        <Card title="Notification preferences" className="side-guide">
          <div className="setting-row">
            <div>
              <strong>Approval updates</strong>
              <span>When attendance is approved or returned</span>
            </div>
            <button className="status-toggle on">
              <i />
            </button>
          </div>
          <div className="setting-row">
            <div>
              <strong>Published marks</strong>
              <span>When new assessment results are available</span>
            </div>
            <button className="status-toggle on">
              <i />
            </button>
          </div>
          <div className="setting-row">
            <div>
              <strong>Email summaries</strong>
              <span>Weekly activity digest</span>
            </div>
            <button className="status-toggle">
              <i />
            </button>
          </div>
        </Card>
      </div>
    </>
  );
}

function Pagination({ total = 0 }: { total?: number }) {
  return (
    <div className="pagination">
      <span>{total === 0 ? "Showing 0 records" : `Showing 1–${total} of ${total} records`}</span>
      <div>
        <button disabled>
          <ChevronDown size={15} />
        </button>
        <button className="active">1</button>
        <button disabled>
          <ChevronRight size={15} />
        </button>
      </div>
    </div>
  );
}

function Modal({
  title,
  children,
  onClose,
  icon,
}: {
  title: string;
  children: React.ReactNode;
  onClose: () => void;
  icon: React.ReactNode;
}) {
  return (
    <div className="modal-backdrop" onMouseDown={onClose}>
      <div className="modal" onMouseDown={(e) => e.stopPropagation()}>
        <div className="modal-head">
          <span>{icon}</span>
          <h2>{title}</h2>
          <button onClick={onClose}>
            <X size={19} />
          </button>
        </div>
        <div className="modal-body">{children}</div>
      </div>
    </div>
  );
}

function Login({ onLogin }: { onLogin: (r: Role, demo?: boolean) => void }) {
  const [role, setRole] = useState<Role>("professor");
  const [mode, setMode] = useState<"signin" | "signup">("signin");
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [fullName, setFullName] = useState("");
  const [authError, setAuthError] = useState("");
  const [authMessage, setAuthMessage] = useState("");
  const [loading, setLoading] = useState(false);

  const handleAuth = async () => {
    setAuthError("");
    setAuthMessage("");
    if (!supabase) {
      onLogin(role, true);
      return;
    }
    if (!email.trim() || !password) {
      setAuthError("Please enter your email and password.");
      return;
    }
    setLoading(true);
    try {
      if (mode === "signin") {
        const { error } = await supabase.auth.signInWithPassword({
          email: email.trim(),
          password,
        });
        if (error) {
          setAuthError(error.message);
        }
      } else {
        const { data, error } = await supabase.auth.signUp({
          email: email.trim(),
          password,
          options: {
            data: { full_name: fullName.trim() || email.split("@")[0] },
          },
        });
        if (error) {
          setAuthError(error.message);
        } else if (!data.session) {
          setAuthMessage("Account created! Check your email to confirm your address before signing in.");
        }
      }
    } finally {
      setLoading(false);
    }
  };

  return (
    <main className="login-page">
      <div className="login-brand">
        <span>
          <GraduationCap size={29} />
        </span>
        <div>
          <strong>Cochin University (CUSAT)</strong>
          <small>Computer Science Department</small>
        </div>
      </div>
      <div className="login-panel">
        <section className="login-intro">
          <div>
            <Badge tone="blue">Academic year 2026–27</Badge>
            <h1>Academic management, built for the classroom.</h1>
            <p>
              One secure workspace for attendance, assessments, student performance and department
              records.
            </p>
          </div>
          <div className="login-metrics">
            <div>
              <b>Live</b>
              <span>Supabase Postgres</span>
            </div>
            <div>
              <b>RBAC</b>
              <span>Row-level security</span>
            </div>
            <div>
              <b>XLSX</b>
              <span>Excel & CSV import</span>
            </div>
          </div>
          <small>
            {isSupabaseConfigured
              ? "Connected to Supabase backend"
              : "Demonstration portal · All records shown are fictional"}
          </small>
        </section>
        <section className="login-form">
          <div className="login-copy">
            <h2>{mode === "signin" ? "Welcome back" : "Create account"}</h2>
            <p>
              {mode === "signin"
                ? "Sign in with Supabase Auth or explore the demo workspace."
                : "Register a new account (defaults to Enumerator role)."}
            </p>
          </div>
          <div className="role-switch">
            <button
              className={role === "professor" ? "active" : ""}
              onClick={() => {
                setRole("professor");
              }}
            >
              <ShieldCheck size={18} />
              <span>
                <strong>Professor</strong>
                <small>Master portal</small>
              </span>
            </button>
            <button
              className={role === "enumerator" ? "active" : ""}
              onClick={() => {
                setRole("enumerator");
              }}
            >
              <ClipboardCheck size={18} />
              <span>
                <strong>Enumerator</strong>
                <small>Attendance portal</small>
              </span>
            </button>
          </div>
          {mode === "signup" && (
            <label>
              <span>Full name</span>
              <input
                value={fullName}
                onChange={(e) => setFullName(e.target.value)}
                placeholder="e.g. Full Name"
              />
            </label>
          )}
          <label>
            <span>Email address</span>
            <div className="input-icon">
              <Mail size={17} />
              <input
                type="email"
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="you@cusat.ac.in"
              />
            </div>
          </label>
          <label>
            <span>Password</span>
            <input
              type="password"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              placeholder="Enter password"
              onKeyDown={(e) => {
                if (e.key === "Enter") void handleAuth();
              }}
            />
          </label>
          {authError && (
            <p style={{ color: "#dc2626", fontSize: 13, margin: 0 }}>{authError}</p>
          )}
          {authMessage && (
            <p style={{ color: "#059669", fontSize: 13, margin: 0 }}>{authMessage}</p>
          )}
          <div className="login-options">
            <label>
              <input type="checkbox" defaultChecked /> Remember me
            </label>
            <button
              type="button"
              onClick={() => {
                setMode(mode === "signin" ? "signup" : "signin");
                setAuthError("");
                setAuthMessage("");
              }}
            >
              {mode === "signin" ? "Need an account?" : "Back to sign in"}
            </button>
          </div>
          <Button
            className="login-button"
            disabled={loading}
            onClick={() => void handleAuth()}
          >
            {loading
              ? "Please wait..."
              : mode === "signin"
                ? "Sign in with Supabase"
                : "Create Supabase account"}{" "}
            <ArrowRight size={16} />
          </Button>
          <Button
            variant="secondary"
            className="login-button"
            onClick={() => onLogin(role, true)}
          >
            Preview {role === "professor" ? "Professor" : "Enumerator"} Demo Mode
          </Button>
          <p className="demo-hint">
            <Sparkles size={14} />{" "}
            {isSupabaseConfigured
              ? "Supabase Auth & Postgres RLS enabled"
              : "Demo mode — configure .env.local to connect Supabase"}
          </p>
        </section>
      </div>
    </main>
  );
}

function AppShell({
  role,
  onLogout,
  userProfile,
  isDemo,
}: {
  role: Role;
  onLogout: () => void;
  userProfile?: ProfileRow | null;
  isDemo?: boolean;
}) {
  const [page, setPage] = useState("dashboard");
  const [collapsed, setCollapsed] = useState(false);
  const [mobileOpen, setMobileOpen] = useState(false);
  const [toast, setToast] = useState("");
  const [profileOpen, setProfileOpen] = useState(false);
  const [liveSessions, setLiveSessions] = useState<typeof sessions | undefined>(undefined);
  const [liveLogs, setLiveLogs] = useState<string[][] | undefined>(undefined);
  const [dbStatus, setDbStatus] = useState<"demo" | "loading" | "connected" | "error">(
    isDemo || !isSupabaseConfigured ? "demo" : "loading",
  );
  const nav = role === "professor" ? professorNav : enumeratorNav;
  const notify = (message: string) => {
    setToast(message);
    window.setTimeout(() => setToast(""), 2800);
  };
  const [liveVersion, setLiveVersion] = useState(0);
  const refreshFromSupabase = async () => {
    if (isDemo || !supabase || !userProfile) return;
    try {
      const [remoteStudents, remoteSessions, remoteAssessments] = await Promise.all([
        fetchStudents(),
        fetchAttendanceSessions(),
        fetchAssessments(),
      ]);
      students.splice(
        0,
        students.length,
        ...remoteStudents.map((s) => ({
          roll: s.roll_number,
          name: s.full_name,
          email: s.email,
          attendance: s.attendance_pct,
          score: s.avg_score,
        })),
      );
      const mappedSessions = remoteSessions.map((s) => ({
        date: formatShortDate(s.session_date),
        periods: s.periods,
        by: s.submitted_by_name,
        total: s.total_students,
        time: s.submitted_time,
        status: s.status,
      }));
      sessions.splice(0, sessions.length, ...mappedSessions);
      setLiveSessions(mappedSessions);
      assessments.splice(
        0,
        assessments.length,
        ...remoteAssessments.map((a) => ({
          name: a.name,
          category: a.category,
          date: formatShortDate(a.assessment_date),
          max: a.max_marks,
          evaluated: a.evaluated_count,
          status: a.status,
        })),
      );
      if (role === "professor") {
        const remoteLogs = await fetchAuditLogs();
        setLiveLogs(
          remoteLogs.map((l) => [
            l.actor_name,
            l.action,
            l.record_affected,
            new Date(l.created_at).toLocaleString("en-GB", {
              day: "2-digit",
              month: "short",
              year: "numeric",
              hour: "2-digit",
              minute: "2-digit",
            }),
            l.summary,
          ]),
        );
      }
      setLiveVersion((v) => v + 1);
      setDbStatus("connected");
    } catch {
      setDbStatus("error");
    }
  };
  useEffect(() => {
    void refreshFromSupabase();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isDemo, userProfile?.id, role]);
  const go = (p: string) => {
    setPage(p);
    setMobileOpen(false);
    window.scrollTo({ top: 0, behavior: "smooth" });
  };
  const content = useMemo(() => {
    if (role === "professor") {
      const pages: Record<string, React.ReactNode> = {
        dashboard: <ProfessorDashboard go={go} liveLogs={liveLogs} />,
        attendance: <AttendanceList go={go} />,
        review: <AttendanceReview go={go} notify={notify} />,
        assessments: <AssessmentList go={go} />,
        "create-assessment": (
          <CreateAssessment
            go={go}
            notify={notify}
            userProfile={userProfile}
            onCreated={refreshFromSupabase}
          />
        ),
        marks: <MarksEntry go={go} notify={notify} />,
        students: <StudentList go={go} />,
        profile: <StudentProfile go={go} />,
        import: (
          <ImportWorkflow
            go={go}
            notify={notify}
            userProfile={userProfile}
            onImported={refreshFromSupabase}
          />
        ),
        performance: <Performance />,
        reports: <Reports notify={notify} />,
        users: <UserManagement notify={notify} userProfile={userProfile} />,
        audit: <AuditLogs liveLogs={liveLogs} />,
      };
      return pages[page] || pages.dashboard;
    }
    const pages: Record<string, React.ReactNode> = {
      dashboard: <EnumeratorDashboard go={go} userProfile={userProfile} />,
      mark: (
        <MarkAttendance
          notify={notify}
          go={go}
          userProfile={userProfile}
          onSaved={refreshFromSupabase}
        />
      ),
      history: <AttendanceHistory liveSessions={liveSessions} />,
      internal: <PublishedMarks />,
      directory: <Directory />,
      account: <MyAccount userProfile={userProfile} />,
    };
    return pages[page] || pages.dashboard;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [page, role, liveSessions, liveLogs, liveVersion, userProfile?.id]);
  const activeNav =
    page === "review"
      ? "attendance"
      : page === "create-assessment" || page === "marks"
        ? "assessments"
        : page === "profile" || page === "import"
          ? "students"
          : page;
  return (
    <div className={`app-shell ${collapsed ? "sidebar-collapsed" : ""}`}>
      {mobileOpen && (
        <button
          className="mobile-overlay"
          onClick={() => setMobileOpen(false)}
          aria-label="Close navigation"
        />
      )}
      <aside className={mobileOpen ? "mobile-open" : ""}>
        <div className="brand">
          <span>
            <GraduationCap size={23} />
          </span>
          <div>
            <strong>CS Academic</strong>
            <small>Cochin University (CUSAT)</small>
          </div>
        </div>
        <button className="collapse-btn" onClick={() => setCollapsed(!collapsed)}>
          <ChevronRight size={16} />
        </button>
        <div className="portal-label">
          {role === "professor" ? "Professor master portal" : "Enumerator portal"}
        </div>
        <nav>
          {nav.map(([id, label, Icon]) => (
            <button
              key={id}
              onClick={() => go(id)}
              className={activeNav === id ? "active" : ""}
              title={label}
            >
              <Icon size={19} />
              <span>{label}</span>
              {activeNav === id && <i />}
            </button>
          ))}
        </nav>
        <div className="sidebar-bottom">
          <button onClick={() => notify("Help centre opened")}>
            <Activity size={19} />
            <span>Help & support</span>
          </button>
          <div className="sidebar-user">
            <span>
              {(userProfile?.full_name || (role === "professor" ? "Professor" : "Enumerator"))
                .split(" ")
                .slice(0, 2)
                .map((n) => n[0])
                .join("")
                .toUpperCase()}
            </span>
            <div>
              <strong>
                {userProfile?.full_name || (role === "professor" ? "Professor" : "Enumerator")}
              </strong>
              <small>
                {userProfile?.title || (role === "professor" ? "Professor" : "Enumerator")}
              </small>
            </div>
            <button onClick={onLogout}>
              <LogOut size={17} />
            </button>
          </div>
        </div>
      </aside>
      <div className="app-body">
        <header>
          <button className="mobile-menu" onClick={() => setMobileOpen(true)}>
            <Menu size={20} />
          </button>
          <div className="term-label">
            <Calendar size={16} />
            <span>Semester 5 · 2026–27</span>
          </div>
          <div className="header-actions">
            <button className="header-search">
              <Search size={17} />
              <span>Search portal...</span>
              <kbd>⌘ K</kbd>
            </button>
            <button className="notification" onClick={() => notify("No new notifications")}>
              <Bell size={19} />
              <i />
            </button>
            <button className="profile-button" onClick={() => setProfileOpen(!profileOpen)}>
              <span>
                {(userProfile?.full_name || (role === "professor" ? "Professor" : "Enumerator"))
                  .split(" ")
                  .slice(0, 2)
                  .map((n) => n[0])
                  .join("")
                  .toUpperCase()}
              </span>
              <div>
                <strong>
                  {userProfile?.full_name || (role === "professor" ? "Professor" : "Enumerator")}
                </strong>
                <small>
                  {userProfile?.title || (role === "professor" ? "Professor" : "Enumerator")}
                </small>
              </div>
              <ChevronDown size={15} />
            </button>
          </div>
          {profileOpen && (
            <div className="profile-menu">
              <button
                onClick={() => {
                  if (role === "enumerator") go("account");
                  setProfileOpen(false);
                }}
              >
                <User size={16} /> My profile
              </button>
              <button>
                <Settings size={16} /> Preferences
              </button>
              <hr />
              <button onClick={onLogout}>
                <LogOut size={16} /> Sign out
              </button>
            </div>
          )}
        </header>
        <main className="content">
          {content}
          <footer>
            Cochin University (CUSAT) · CS Academic Portal ·{" "}
            {dbStatus === "connected"
              ? "Supabase live data"
              : dbStatus === "loading"
                ? "Syncing with Supabase..."
                : dbStatus === "error"
                  ? "Supabase sync unavailable (showing fallback data)"
                  : "Demo preview mode"}
          </footer>
        </main>
      </div>
      {toast && (
        <div className="toast">
          <CheckCircle2 size={18} />
          <span>{toast}</span>
          <button onClick={() => setToast("")}>
            <X size={15} />
          </button>
        </div>
      )}
    </div>
  );
}

export default function App() {
  const [role, setRole] = useState<Role | null>(null);
  const [isDemo, setIsDemo] = useState(false);
  const [profile, setProfile] = useState<ProfileRow | null>(null);

  useEffect(() => {
    if (!supabase) return;
    let active = true;
    const syncUser = async (userId: string | undefined) => {
      if (!userId) {
        if (active && !isDemo) {
          setProfile(null);
          setRole(null);
        }
        return;
      }
      const userProfile = await fetchCurrentProfile(userId);
      if (active) {
        setIsDemo(false);
        setProfile(userProfile);
        setRole(userProfile?.role ?? "enumerator");
      }
    };
    void supabase.auth.getSession().then(({ data }) => syncUser(data.session?.user.id));
    const {
      data: { subscription },
    } = supabase.auth.onAuthStateChange((_event, session) => {
      void syncUser(session?.user.id);
    });
    return () => {
      active = false;
      subscription.unsubscribe();
    };
  }, [isDemo]);

  const handleLogout = async () => {
    if (supabase && !isDemo) {
      await supabase.auth.signOut();
    }
    setIsDemo(false);
    setProfile(null);
    setRole(null);
  };

  return role ? (
    <AppShell
      role={role}
      userProfile={profile}
      isDemo={isDemo}
      onLogout={() => void handleLogout()}
    />
  ) : (
    <Login
      onLogin={(r, demo) => {
        setIsDemo(Boolean(demo));
        setRole(r);
      }}
    />
  );
}
