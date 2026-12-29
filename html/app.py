from collections import defaultdict
from datetime import datetime
from pathlib import Path
import json
import os
import re
import sqlite3

from flask import (
    Flask,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_from_directory,
    session,
    url_for,
)
from openpyxl import load_workbook
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY","smart-campus-secret-2026-xyz")
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads" / "assignments"
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
app.config["UPLOAD_FOLDER"] = str(UPLOAD_DIR)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

EXCEL_FILES = [
    BASE_DIR / "Student_and_Faculty_Database_Complete.xlsx",
    BASE_DIR.parent / "Student_and_Faculty_Database_Complete.xlsx",
    BASE_DIR / "Updated_Student_Database_2026.xlsx",
    BASE_DIR / "Student_and_Faculty_Database.xlsx",
    BASE_DIR.parent / "Student_and_Faculty_Database.xlsx",
    BASE_DIR.parent / ".vscode" / "Student_and_Faculty_Database" / "Student_and_Faculty_Database-v6.xlsx",
    BASE_DIR.parent / ".vscode" / "Student_and_Faculty_Database" / "Student_and_Faculty_Database.xlsx",
    BASE_DIR / "Student_and_Faculty_Database-v6.xlsx",
]
DB_FILE = BASE_DIR / "smart_campus.db"
ACCOUNTS_JSON = BASE_DIR / "accounts.json"

ADMIN_IDS = {"ADM001", "ADMIN01", "ADMIN"}
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD")

TIMETABLE_DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
TIMETABLE_SLOTS = [
    "09:00 AM - 10:00 AM",
    "10:00 AM - 11:00 AM",
    "11:00 AM - 12:00 PM",
    "12:00 PM - 01:00 PM",
    "01:00 PM - 02:00 PM",
]
TIMETABLE_HEADERS = ["Day / Time"] + TIMETABLE_SLOTS


@app.context_processor
def inject_globals():
    return {"current_app": app}


def get_db():
    con = sqlite3.connect(DB_FILE)
    con.row_factory = sqlite3.Row
    return con


def q_all(sql, params=()):
    con = get_db()
    rows = [dict(r) for r in con.execute(sql, params).fetchall()]
    con.close()
    return rows


def exec_db(sql, params=()):
    con = get_db()
    cur = con.execute(sql, params)
    last_id = cur.lastrowid
    con.commit()
    con.close()
    return last_id


def _table_cols(con, table_name):
    return {r[1] for r in con.execute(f"PRAGMA table_info({table_name})").fetchall()}


def ensure_columns(con):
    stu_cols = _table_cols(con, "students")
    if "plain_password" not in stu_cols:
        con.execute("ALTER TABLE students ADD COLUMN plain_password TEXT")
    if "pending_fee_amount" not in stu_cols:
        con.execute("ALTER TABLE students ADD COLUMN pending_fee_amount REAL DEFAULT 0")
    if "fee_approved" not in stu_cols:
        con.execute("ALTER TABLE students ADD COLUMN fee_approved INTEGER DEFAULT 0")

    fac_cols = _table_cols(con, "faculty")
    if "phone" not in fac_cols:
        con.execute("ALTER TABLE faculty ADD COLUMN phone TEXT")

    q_cols = _table_cols(con, "student_queries")
    if "hidden_from_dash" not in q_cols:
        con.execute("ALTER TABLE student_queries ADD COLUMN hidden_from_dash INTEGER DEFAULT 0")
    if "forwarded_to_hod" not in q_cols:
        con.execute("ALTER TABLE student_queries ADD COLUMN forwarded_to_hod INTEGER DEFAULT 0")

    ann_cols = _table_cols(con, "app_announcements")
    if "posted_by_role" not in ann_cols:
        con.execute("ALTER TABLE app_announcements ADD COLUMN posted_by_role TEXT DEFAULT 'admin'")
    if "posted_by_name" not in ann_cols:
        con.execute("ALTER TABLE app_announcements ADD COLUMN posted_by_name TEXT DEFAULT 'Admin'")

    sub_cols = _table_cols(con, "assignment_submissions")
    if "reply_text" not in sub_cols:
        con.execute("ALTER TABLE assignment_submissions ADD COLUMN reply_text TEXT")


def initialize_database():
    con = get_db()
    con.executescript("""
    CREATE TABLE IF NOT EXISTS students (
        student_id TEXT PRIMARY KEY, name TEXT, department TEXT, email TEXT,
        dob TEXT, parent_details TEXT, blood_group TEXT, address TEXT,
        fee_status TEXT, pending_fee_amount REAL DEFAULT 0, fee_approved INTEGER DEFAULT 0,
        attendance_pct REAL, avg_internal REAL, exam_result TEXT, cgpa TEXT,
        hall_ticket_status TEXT, password_hash TEXT, plain_password TEXT,
        is_registered INTEGER DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS subject_attendance (
        id INTEGER PRIMARY KEY AUTOINCREMENT, student_id TEXT, student_name TEXT,
        department TEXT, subject_name TEXT, attendance_pct REAL
    );
    CREATE TABLE IF NOT EXISTS faculty_attendance_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT, department TEXT NOT NULL,
        subject_name TEXT NOT NULL, attendance_date TEXT NOT NULL,
        student_id TEXT NOT NULL, status TEXT NOT NULL,
        marked_by TEXT, created_at TEXT,
        UNIQUE(department, subject_name, attendance_date, student_id)
    );
    CREATE TABLE IF NOT EXISTS marks_results (
        id INTEGER PRIMARY KEY AUTOINCREMENT, student_id TEXT, student_name TEXT,
        department TEXT, subject_name TEXT, internal_marks REAL, exam_marks REAL
    );
    CREATE TABLE IF NOT EXISTS student_timetable (
        id INTEGER PRIMARY KEY AUTOINCREMENT, department TEXT, day TEXT,
        p1 TEXT, p2 TEXT, p3 TEXT, lunch TEXT, p4 TEXT, p5 TEXT
    );
    CREATE TABLE IF NOT EXISTS faculty (
        faculty_id TEXT PRIMARY KEY, name TEXT, department TEXT, email TEXT,
        phone TEXT, designation TEXT, assigned_subjects TEXT, roles TEXT,
        timetable_summary TEXT, is_hod INTEGER DEFAULT 0,
        password_hash TEXT, status TEXT DEFAULT 'Not Registered'
    );
    CREATE TABLE IF NOT EXISTS faculty_timetable (
        id INTEGER PRIMARY KEY AUTOINCREMENT, faculty_id TEXT, faculty_name TEXT,
        department TEXT, day TEXT, p1 TEXT, p2 TEXT, p3 TEXT, p4 TEXT, p5 TEXT
    );
    CREATE TABLE IF NOT EXISTS student_queries (
        query_id INTEGER PRIMARY KEY AUTOINCREMENT, student_id TEXT NOT NULL,
        subject TEXT NOT NULL, message TEXT NOT NULL, department TEXT,
        assigned_faculty_email TEXT, assigned_faculty_name TEXT,
        forwarded_to_hod INTEGER DEFAULT 0,
        reply TEXT, status TEXT DEFAULT 'Pending', hidden_from_dash INTEGER DEFAULT 0,
        created_at TEXT, replied_at TEXT
    );
    CREATE TABLE IF NOT EXISTS app_announcements (
        id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT, message TEXT,
        posted_by_role TEXT DEFAULT 'admin', posted_by_name TEXT DEFAULT 'Admin',
        created_at TEXT
    );
    CREATE TABLE IF NOT EXISTS app_events (
        id INTEGER PRIMARY KEY AUTOINCREMENT, event_name TEXT, description TEXT,
        event_date TEXT, venue TEXT
    );
    CREATE TABLE IF NOT EXISTS department_assignments (
        id INTEGER PRIMARY KEY AUTOINCREMENT, department TEXT NOT NULL,
        subject_name TEXT, title TEXT NOT NULL, description TEXT,
        due_date TEXT, posted_by TEXT, created_at TEXT
    );
    CREATE TABLE IF NOT EXISTS assignment_completions (
        id INTEGER PRIMARY KEY AUTOINCREMENT, assignment_id INTEGER NOT NULL,
        student_id TEXT NOT NULL, completed INTEGER DEFAULT 0, updated_at TEXT,
        UNIQUE(assignment_id, student_id)
    );
    CREATE TABLE IF NOT EXISTS assignment_submissions (
        id INTEGER PRIMARY KEY AUTOINCREMENT, assignment_id INTEGER,
        student_id TEXT NOT NULL, department TEXT, subject_name TEXT,
        assignment_name TEXT NOT NULL, file_name TEXT NOT NULL,
        reply_text TEXT, submitted_at TEXT
    );
    """)
    ensure_columns(con)
    if con.execute("SELECT COUNT(*) FROM students").fetchone()[0] == 0:
        excel = next((p for p in EXCEL_FILES if p.exists()), None)
        if excel:
            try:
                load_excel(con, excel)
            except Exception as exc:
                app.logger.warning("Excel import skipped for %s: %s", excel, exc)
    con.commit()
    con.close()


def load_excel(con, path):
    wb = load_workbook(path, data_only=True)
    if "Student Information" in wb.sheetnames:
        for r in wb["Student Information"].iter_rows(min_row=5, values_only=True):
            if r and str(r[0] or "").startswith("STU"):
                v = (["" if x is None else x for x in r[:14]] + [""] * 14)[:14]
                con.execute(
                    "INSERT OR REPLACE INTO students (student_id, name, department, email, "
                    "dob, parent_details, blood_group, address, fee_status, attendance_pct, "
                    "avg_internal, exam_result, cgpa, hall_ticket_status) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    tuple(v),
                )
    if "Subject Wise Attendance" in wb.sheetnames:
        dept, hdr = "", []
        for r in wb["Subject Wise Attendance"].iter_rows(min_row=3, values_only=True):
            if not r or not any(r):
                continue
            f = str(r[0] or "").strip()
            if f.startswith("DEPARTMENT:"):
                dept = f.split(":")[1].split("(")[0].strip()
            elif f == "Student ID":
                hdr = [str(c or "").strip() for c in r]
            elif f.startswith("STU") and hdr:
                for i in range(3, min(8, len(r))):
                    if r[i] is not None and str(r[i]).strip() != "":
                        con.execute(
                            "INSERT INTO subject_attendance (student_id, student_name, "
                            "department, subject_name, attendance_pct) VALUES (?,?,?,?,?)",
                            (f, str(r[1] or ""), dept, hdr[i].replace("(%)", "").strip(), float(r[i])),
                        )
    if "Internal Marks & Exam Results" in wb.sheetnames:
        dept, hdr = "", []
        for r in wb["Internal Marks & Exam Results"].iter_rows(min_row=4, values_only=True):
            if not r or not any(r):
                continue
            f = str(r[0] or "").strip()
            if f.startswith("DEPARTMENT:"):
                dept = f.split(":")[1].split("(")[0].strip()
            elif f == "Student ID":
                hdr = [str(c or "").strip() for c in r]
            elif f.startswith("STU") and hdr:
                for i in range(3, 8):
                    sub = hdr[i].replace(" (Int/40)", "").strip() if i < len(hdr) else f"Sub {i-2}"
                    im = float(r[i]) if i < len(r) and r[i] is not None else 0.0
                    em = float(r[i + 6]) if (i + 6) < len(r) and r[i + 6] is not None else 0.0
                    con.execute(
                        "INSERT INTO marks_results (student_id, student_name, department, "
                        "subject_name, internal_marks, exam_marks) VALUES (?,?,?,?,?,?)",
                        (f, str(r[1] or ""), dept, sub, im, em),
                    )
    if "Student Weekly Timetable" in wb.sheetnames:
        dept = ""
        for r in wb["Student Weekly Timetable"].iter_rows(min_row=3, values_only=True):
            if not r or not any(r):
                continue
            f = str(r[0] or "").strip()
            if f.startswith("DEPARTMENT:"):
                dept = f.split(":")[1].split("—")[0].strip()
            elif f in ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"):
                v = (["" if x is None else str(x) for x in r[1:7]] + [""] * 6)[:6]
                con.execute(
                    "INSERT INTO student_timetable (department, day, p1, p2, p3, lunch, p4, p5) "
                    "VALUES (?,?,?,?,?,?,?,?)",
                    (dept, f, v[0], v[1], v[2], v[3], v[4], v[5]),
                )
    if "Faculty Information" in wb.sheetnames:
        for r in wb["Faculty Information"].iter_rows(min_row=5, values_only=True):
            if r and str(r[0] or "").startswith("FAC"):
                v = (["" if x is None else str(x).strip() for x in r[:8]] + [""] * 8)[:8]
                con.execute(
                    "INSERT OR REPLACE INTO faculty (faculty_id, name, department, email, "
                    "designation, assigned_subjects, roles, timetable_summary, is_hod) "
                    "VALUES (?,?,?,?,?,?,?,?,?)",
                    (v[0], v[1], v[2], v[3].lower(), v[4], v[5], v[6], v[7], 1 if "HOD" in v[4].upper() else 0),
                )
    if "Faculty Weekly Timetable" in wb.sheetnames:
        fid = fname = dept = ""
        for r in wb["Faculty Weekly Timetable"].iter_rows(min_row=4, values_only=True):
            if not r or not any(r):
                continue
            if r[0] and str(r[0]).strip().startswith("FAC"):
                fid, fname, dept = str(r[0]).strip(), str(r[1] or "").strip(), str(r[2] or "").strip()
            day = str(r[4] or "").strip()
            if day in ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"):
                s = (["" if x is None else str(x) for x in r[5:10]] + [""] * 5)[:5]
                con.execute(
                    "INSERT INTO faculty_timetable (faculty_id, faculty_name, department, "
                    "day, p1, p2, p3, p4, p5) VALUES (?,?,?,?,?,?,?,?,?)",
                    (fid, fname, dept, day, s[0], s[1], s[2], s[3], s[4]),
                )


def _sync_accounts_json(role, identifier, extra=None):
    data = {}
    if ACCOUNTS_JSON.exists():
        try:
            data = json.loads(ACCOUNTS_JSON.read_text(encoding="utf-8"))
        except Exception:
            data = {}
    data.setdefault(role, {})[identifier] = {
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        **(extra or {}),
    }
    try:
        ACCOUNTS_JSON.write_text(json.dumps(data, indent=2), encoding="utf-8")
    except Exception:
        pass


def _norm_dept(val):
    return re.sub(r"[^a-z0-9]", "", (val or "").lower())


def _match_faculty_for_subject(subject_name, dept_faculty):
    sub_clean = (subject_name or "").strip().lower()
    sub_code = sub_clean.split("-")[0].strip() if "-" in sub_clean else sub_clean
    for f in dept_faculty:
        assigned = (f.get("assigned_subjects") or "").lower()
        if (sub_clean and sub_clean in assigned) or (sub_code and len(sub_code) >= 3 and sub_code in assigned):
            return f
    return None


def _get_hod_for_department(dept):
    rows = q_all(
        "SELECT * FROM faculty WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) "
        "AND (is_hod=1 OR UPPER(COALESCE(designation,'')) LIKE '%HOD%') LIMIT 1",
        (dept,),
    )
    return rows[0] if rows else None


def _build_student_timetable_grid(tt_db):
    by_day = {r["day"]: r for r in tt_db if r.get("day")}
    rows = []
    for idx, slot_label in enumerate(TIMETABLE_SLOTS, start=1):
        field = "lunch" if idx == 4 else f"p{idx if idx < 4 else idx - 1}"
        slots = {}
        for day in TIMETABLE_DAYS:
            rec = by_day.get(day)
            slots[day] = (rec.get(field) or "").strip() if rec else ""
        rows.append({"time_slot": slot_label, "slots": slots})
    return rows


def _fee_info_for_student(stu):
    status = (stu.get("fee_status") or "").strip().lower()
    pending_amt = float(stu.get("pending_fee_amount") or 0)
    approved = int(stu.get("fee_approved") or 0)
    if status == "paid" and pending_amt <= 0:
        return {
            "status_label": "Paid",
            "pending_fee": 0,
            "full_fee_paid_text": "Full Fee Paid",
            "fee_approved": approved,
            "payment_status": "full",
        }
    return {
        "status_label": stu.get("fee_status") or "Pending",
        "pending_fee": pending_amt,
        "full_fee_paid_text": "Pending Fees",
        "fee_approved": approved,
        "payment_status": "pending",
    }


def s_bundle(sid):
    stu = q_all("SELECT * FROM students WHERE student_id=?", (sid,))
    if not stu:
        return None
    s = stu[0]
    dept = (s.get("department") or "").strip()
    att = q_all("SELECT * FROM subject_attendance WHERE student_id=?", (sid,))
    marks = q_all("SELECT * FROM marks_results WHERE student_id=?", (sid,))
    pct = float(s["attendance_pct"]) if s["attendance_pct"] not in (None, "") else (
        round(sum(float(a["attendance_pct"] or 0) for a in att) / len(att), 2) if att else 0.0
    )
    tt_db = q_all("SELECT * FROM student_timetable WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) ORDER BY id ASC", (dept,))
    dept_faculty = q_all("SELECT * FROM faculty WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) ORDER BY name ASC", (dept,))
    all_faculty = q_all("SELECT * FROM faculty ORDER BY department ASC, name ASC")
    hod = _get_hod_for_department(dept)

    subject_list = [a["subject_name"] for a in att if a.get("subject_name")] or [
        m["subject_name"] for m in marks if m.get("subject_name")
    ]
    seen_subs = set()
    subject_rows = []
    for sub in subject_list:
        key = sub.strip().lower()
        if key in seen_subs:
            continue
        seen_subs.add(key)
        fac = _match_faculty_for_subject(sub, dept_faculty)
        subject_rows.append({
            "subject_name": sub,
            "faculty_name": fac["name"] if fac else "Not Assigned",
            "faculty_email": fac["email"] if fac else "--",
            "college_id": fac["faculty_id"] if fac else "--",
        })

    all_assignments = q_all(
        """
        SELECT da.*, COALESCE(ac.completed, 0) AS completed
        FROM department_assignments da
        LEFT JOIN assignment_completions ac
            ON da.id = ac.assignment_id AND ac.student_id = ?
        WHERE UPPER(TRIM(da.department)) IN (UPPER(TRIM(?)), 'ALL')
        ORDER BY da.id DESC
        """,
        (sid, dept),
    )
    pending_assignments = [a for a in all_assignments if not a.get("completed")]
    submitted_ids = [str(a["id"]) for a in all_assignments if a.get("completed")]
    submissions = q_all("SELECT * FROM assignment_submissions WHERE student_id=? ORDER BY id DESC", (sid,))

    clean_attendance = [
        {"subject_name": a["subject_name"], "attendance_pct": a["attendance_pct"]}
        for a in att
    ]
    announcements = q_all("SELECT * FROM app_announcements ORDER BY id DESC")
    admin_announcements = [a for a in announcements if (a.get("posted_by_role") or "admin") == "admin"]

    raw_queries = q_all("SELECT * FROM student_queries WHERE student_id=? ORDER BY query_id DESC", (sid,))
    queries = [{**q, "query_text": q.get("message", "")} for q in raw_queries]

    marks_list = []
    for m in marks:
        ext = m.get("exam_marks")
        res_status = "Pass" if (ext is not None and float(ext) >= 40) else "Fail"
        marks_list.append({**m, "result_status": res_status})

    tt_grid = _build_student_timetable_grid(tt_db)
    return {
        "student": s,
        "attendance": clean_attendance,
        "subject_attendance": [{"subject": a["subject_name"], "pct": a["attendance_pct"]} for a in att[:5]],
        "overall_attendance": pct,
        "marks": marks,
        "marks_list": marks_list,
        "whole_cgpa": s.get("cgpa") or "--",
        "fee_info": _fee_info_for_student(s),
        "subjects": subject_rows,
        "subject_faculty_list": subject_rows,
        "semester_subjects": subject_rows,
        "department_staff_names": [f["name"] for f in dept_faculty if f.get("name")],
        "staff_list": dept_faculty,
        "hod_name": hod["name"] if hod else "",
        "assignments": all_assignments,
        "pending_assignments": pending_assignments,
        "submitted_assignment_ids": submitted_ids,
        "submissions": submissions,
        "timetables": {dept: tt_grid},
        "timetable_days": TIMETABLE_DAYS,
        "timetable_headers": TIMETABLE_HEADERS,
        "timetable_rows": tt_grid,
        "faculty_records": dept_faculty,
        "all_faculty": all_faculty,
        "queries": queries,
        "announcements": announcements,
        "admin_announcements": admin_announcements,
        "events": q_all("SELECT * FROM app_events ORDER BY id DESC"),
        "attendance_summary": {"percentage": pct, "subjects_count": len(att)},
    }


def _faculty_bundle(fid, selected_dept=None):
    rows = q_all("SELECT * FROM faculty WHERE faculty_id=?", (fid,))
    if not rows:
        return None
    fac = rows[0]
    own_dept = (fac.get("department") or "").strip()
    all_depts = [
        r["department"]
        for r in q_all("SELECT DISTINCT department FROM students WHERE department IS NOT NULL AND TRIM(department) != '' ORDER BY department")
    ]
    dept = (selected_dept or own_dept or (all_depts[0] if all_depts else "")).strip()

    students = q_all("SELECT * FROM students WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) ORDER BY student_id", (dept,))
    all_students = q_all("SELECT * FROM students ORDER BY student_id")
    dept_faculty = q_all("SELECT * FROM faculty WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) ORDER BY name ASC", (dept,))
    all_faculty = q_all("SELECT * FROM faculty ORDER BY department ASC, name ASC")

    marks = q_all("SELECT * FROM marks_results WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) ORDER BY student_id", (dept,))
    att_logs = q_all("SELECT * FROM faculty_attendance_log WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) ORDER BY id DESC", (dept,))
    tt_db = q_all("SELECT * FROM student_timetable WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) ORDER BY id ASC", (dept,))
    fac_tt = q_all("SELECT * FROM faculty_timetable WHERE faculty_id=? ORDER BY id ASC", (fid,))

    queries = q_all(
        """
        SELECT q.*, s.name AS student_name
        FROM student_queries q
        LEFT JOIN students s ON q.student_id = s.student_id
        WHERE UPPER(TRIM(q.department))=UPPER(TRIM(?))
           OR LOWER(COALESCE(q.assigned_faculty_email,''))=LOWER(?)
        ORDER BY q.query_id DESC
        """,
        (dept, fac.get("email") or ""),
    )
    assignments = q_all(
        "SELECT * FROM department_assignments WHERE UPPER(TRIM(department)) IN (UPPER(TRIM(?)), 'ALL') ORDER BY id DESC",
        (dept,),
    )
    submissions = q_all(
        "SELECT * FROM assignment_submissions WHERE UPPER(TRIM(department))=UPPER(TRIM(?)) ORDER BY id DESC",
        (dept,),
    )
    announcements = q_all("SELECT * FROM app_announcements ORDER BY id DESC")
    events = q_all("SELECT * FROM app_events ORDER BY id DESC")
    tt_grid = _build_student_timetable_grid(tt_db)

    return {
        "faculty": fac,
        "faculty_id": fid,
        "name": fac.get("name") or fid,
        "department": dept,
        "own_department": own_dept,
        "departments": all_depts,
        "students": students,
        "all_students": all_students,
        "total_students": len(students),
        "dept_faculty": dept_faculty,
        "faculty_records": all_faculty,
        "marks": marks,
        "attendance_logs": att_logs,
        "timetable_rows_raw": tt_db,
        "timetable_rows": tt_grid,
        "timetable_days": TIMETABLE_DAYS,
        "timetable_headers": TIMETABLE_HEADERS,
        "timetables": {dept: tt_grid},
        "faculty_timetable": fac_tt,
        "queries": queries,
        "assignments": assignments,
        "submissions": submissions,
        "announcements": announcements,
        "events": events,
    }


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/signup", methods=["GET", "POST"])
def signup():
    if request.method == "POST":
        sid = request.form.get("student_id", request.form.get("reg_no", "")).strip().upper()
        name = request.form.get("name", "").strip()
        pw = request.form.get("password", "")
        stu = q_all("SELECT * FROM students WHERE student_id=?", (sid,))
        if not stu or (stu[0].get("name") or "").strip().lower() != name.lower():
            flash("Student ID and Name do not match database.")
            return redirect(url_for("signup"))
        if stu[0]["is_registered"] and stu[0]["password_hash"]:
            flash("Account already exists. Please login.")
            return redirect(url_for("student_login"))
        exec_db(
            "UPDATE students SET password_hash=?, plain_password=?, is_registered=1 WHERE student_id=?",
            (generate_password_hash(pw), None, sid),
        )
        _sync_accounts_json("students", sid, {"name": name, "status": "registered"})
        flash("Account created. Please login.")
        return redirect(url_for("student_login"))
    return render_template("signup.html")


@app.route("/student", methods=["GET", "POST"])
@app.route("/student_login", methods=["GET", "POST"])
def student_login():
    if request.method == "POST":
        sid = request.form.get("student_id", request.form.get("reg_no", "")).strip().upper()
        pw = request.form.get("password", "")
        stu = q_all("SELECT * FROM students WHERE student_id=?", (sid,))
        if stu and stu[0]["password_hash"] and check_password_hash(stu[0]["password_hash"], pw):
            
            session.clear()
            session.update({"role": "student", "student_id": sid})
            return redirect(url_for("student_dashboard"))
        flash("Invalid Student ID or Password.")
    return render_template("student.html")


@app.route("/student_dashboard")
@app.route("/studentdashboard")
def student_dashboard():
    if session.get("role") != "student":
        return redirect(url_for("student_login"))
    b = s_bundle(session["student_id"])
    if not b:
        session.clear()
        return redirect(url_for("student_login"))
    return render_template(
        "studentdashboard.html",
        student=b["student"],
        student_id=session["student_id"],
        name=b["student"]["name"],
        department=b["student"]["department"],
        overall_attendance=b["overall_attendance"],
        subject_attendance=b["subject_attendance"],
        marks_list=b["marks_list"],
        whole_cgpa=b["whole_cgpa"],
        fee_info=b["fee_info"],
        subjects=b["subjects"],
        timetable_days=b["timetable_days"],
        timetable_headers=b["timetable_headers"],
        timetable_rows=b["timetable_rows"],
        assignments=b["assignments"],
        pending_assignments=b["pending_assignments"],
        submitted_assignment_ids=b["submitted_assignment_ids"],
        submissions=b["submissions"],
        attendance_summary=b["attendance_summary"],
        announcements=b["announcements"],
        admin_announcements=b["admin_announcements"],
        events=b["events"],
        timetables=b["timetables"],
        queries=b["queries"],
        records=b,
    )


@app.route("/student/assignment_status", methods=["POST"])
def assignment_status():
    if session.get("role") != "student":
        return redirect(url_for("student_login"))
    sid = session["student_id"]
    assignment_id = request.form.get("assignment_id")
    raw_choice = (request.form.get("status") or request.form.get("answer") or "no").strip().lower()
    completed = 1 if raw_choice in {"yes", "completed", "complete", "done"} else 0
    reply_text = (request.form.get("reply_text") or "").strip()

    if assignment_id:
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        exec_db(
            """
            INSERT INTO assignment_completions (assignment_id, student_id, completed, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(assignment_id, student_id)
            DO UPDATE SET completed=excluded.completed, updated_at=excluded.updated_at
            """,
            (assignment_id, sid, completed, now_str),
        )
        if reply_text:
            stu = q_all("SELECT department FROM students WHERE student_id=?", (sid,))
            dept = stu[0]["department"] if stu else ""
            exec_db(
                """
                INSERT INTO assignment_submissions
                    (assignment_id, student_id, department, subject_name, assignment_name, file_name, reply_text, submitted_at)
                VALUES (?, ?, ?, ?, ?, '', ?, ?)
                """,
                (assignment_id, sid, dept, "", f"Assignment #{assignment_id}", reply_text, now_str),
            )
        flash("Assignment marked as completed." if completed else "Kept in pending assignments.")
    return redirect(request.referrer or url_for("student_dashboard"))


@app.route("/student/upload_assignment", methods=["POST"])
@app.route("/upload_assignment", methods=["POST"])
def upload_assignment():
    if session.get("role") != "student":
        return redirect(url_for("student_login"))
    sid = session["student_id"]
    b = s_bundle(sid)
    if not b:
        return redirect(url_for("student_login"))

    assignment_id = request.form.get("assignment_id") or None
    assignment_name = (request.form.get("assignment_name") or "").strip()
    subject_name = (request.form.get("subject_name") or "").strip()
    pdf = request.files.get("assignment_file") or request.files.get("pdf_file")

    if not pdf or not pdf.filename:
        flash("Please select a PDF file to upload.")
        return redirect(request.referrer or url_for("student_dashboard"))
    if not pdf.filename.lower().endswith(".pdf"):
        flash("Only PDF files are allowed.")
        return redirect(request.referrer or url_for("student_dashboard"))

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    safe_name = secure_filename(f"{sid}_{datetime.now().strftime('%Y%m%d%H%M%S')}_{pdf.filename}")
    pdf.save(UPLOAD_DIR / safe_name)

    exec_db(
        """
        INSERT INTO assignment_submissions
            (assignment_id, student_id, department, subject_name, assignment_name, file_name, submitted_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            assignment_id,
            sid,
            b["student"]["department"],
            subject_name,
            assignment_name or pdf.filename,
            safe_name,
            now_str,
        ),
    )
    if assignment_id:
        exec_db(
            """
            INSERT INTO assignment_completions (assignment_id, student_id, completed, updated_at)
            VALUES (?, ?, 1, ?)
            ON CONFLICT(assignment_id, student_id)
            DO UPDATE SET completed=1, updated_at=excluded.updated_at
            """,
            (assignment_id, sid, now_str),
        )
    flash("Assignment PDF uploaded successfully.")
    return redirect(request.referrer or url_for("student_dashboard"))


@app.route("/uploads/assignments/<path:filename>")
@app.route("/uploaded_file/<path:filename>")
def uploaded_file(filename):
    if not session.get("role"):
        return redirect(url_for("home"))
    if session.get("role") == "student" and not filename.startswith(session["student_id"] + "_"):
        return "Not allowed", 403
    return send_from_directory(app.config["UPLOAD_FOLDER"], secure_filename(filename), as_attachment=False)


@app.route("/student_pages/<page>", methods=["GET", "POST"])
@app.route("/student_page/<page>", methods=["GET", "POST"])
def student_pages(page):
    if session.get("role") != "student":
        return redirect(url_for("student_login"))
    sid = session["student_id"]
    b = s_bundle(sid)
    if not b:
        session.clear()
        return redirect(url_for("student_login"))

    if page == "submit_query" and request.method == "POST":
        subj = request.form.get("subject", "").strip()
        msg = (request.form.get("query_text") or request.form.get("message") or "").strip()
        dept = request.form.get("department", b["student"]["department"]).strip()
        if subj and msg:
            exec_db(
                "INSERT INTO student_queries (student_id, subject, message, department, forwarded_to_hod, status, created_at) "
                "VALUES (?, ?, ?, ?, 0, 'Pending Admin', ?)",
                (sid, subj, msg, dept, datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            )
            flash("Query sent to Admin.")
            return redirect(url_for("student_pages", page="my_queries"))
        flash("Enter subject and message.")

    displayed_password = b["student"].get("plain_password") or session.get("login_password") or "--"

    return render_template(
        "student_pages.html",
        page=page,
        student=b["student"],
        student_id=sid,
        name=b["student"]["name"],
        department=b["student"]["department"],
        displayed_password=displayed_password,
        overall_attendance=b["overall_attendance"],
        subject_attendance=b["subject_attendance"],
        marks_list=b["marks_list"],
        whole_cgpa=b["whole_cgpa"],
        fee_info=b["fee_info"],
        subjects=b["subjects"],
        subject_faculty_list=b["subject_faculty_list"],
        semester_subjects=b["semester_subjects"],
        staff_list=b["staff_list"],
        hod_name=b["hod_name"],
        assignments=b["assignments"],
        pending_assignments=b["pending_assignments"],
        submitted_assignment_ids=b["submitted_assignment_ids"],
        submissions=b["submissions"],
        records=b.get(page, []),
        announcements=b["announcements"],
        admin_announcements=b["admin_announcements"],
        events=b["events"],
        timetables=b["timetables"],
        timetable_days=b["timetable_days"],
        timetable_headers=b["timetable_headers"],
        timetable_rows=b["timetable_rows"],
        queries=b["queries"],
        faculty_records=b["faculty_records"],
        all_faculty=b["all_faculty"],
        attendance_summary=b["attendance_summary"],
        data=b,
    )
from chatbot_engine import answer_question


@app.route("/student_page/ai_chatbot/ask", methods=["POST"])
def student_chatbot_ask():
    if session.get("role") != "student":
        return jsonify({"reply": "Please login as a student first."}), 401
    question = ((request.get_json(silent=True) or {}).get("message") or "").strip()
    return jsonify({"reply": answer_question(question, session["student_id"])})
    
@app.route("/submit_query", methods=["POST"])
def submit_query():
    return student_pages("submit_query")


@app.route("/student_logout")
def student_logout():
    session.clear()
    return redirect(url_for("student_login"))


@app.route("/faculty_signup", methods=["GET", "POST"])
def faculty_signup():
    if request.method == "POST":
        fid = request.form.get("faculty_id", "").strip().upper()
        dept = request.form.get("department", "").strip()
        name = request.form.get("name", "").strip()
        phone = request.form.get("phone", "").strip()
        pw = request.form.get("password", "")
        fac = q_all("SELECT * FROM faculty WHERE faculty_id=?", (fid,))
        if not fac:
            flash("Faculty ID not found in database.")
            return redirect(url_for("faculty_signup"))
        if (fac[0].get("status") or "").strip().lower() == "rejected":
            flash("Your registration was rejected by Admin. Re-signup is not allowed.")
            return redirect(url_for("faculty_signup"))
        if (fac[0].get("name") or "").strip().lower() != name.lower() or (
            fac[0].get("department") or ""
        ).strip().lower() != dept.lower():
            flash("Faculty ID, Name, and Department do not match database.")
            return redirect(url_for("faculty_signup"))
        exec_db(
            "UPDATE faculty SET password_hash=?, phone=COALESCE(NULLIF(?, ''), phone), status='Pending' WHERE faculty_id=?",
            (generate_password_hash(pw), phone, fid),
        )
        _sync_accounts_json("faculty", fid, {"name": name, "department": dept, "status": "Pending"})
        flash("Faculty registration submitted for Admin approval.")
        return redirect(url_for("faculty_login"))
    return render_template("faculty_signup.html")


@app.route("/faculty", methods=["GET", "POST"])
@app.route("/faculty_login", methods=["GET", "POST"])
def faculty_login():
    if request.method == "POST":
        ident = request.form.get("faculty_id", request.form.get("email", "")).strip()
        pw = request.form.get("password", "")
        fac = q_all(
            "SELECT * FROM faculty WHERE UPPER(faculty_id)=? OR LOWER(email)=?",
            (ident.upper(), ident.lower()),
        )
        if fac:
            status = (fac[0].get("status") or "").strip().lower()
            stored_hash = fac[0].get("password_hash") or ""
            if stored_hash and check_password_hash(stored_hash, pw):
                if status == "rejected":
                    flash("Faculty account rejected by Admin.")
                    return redirect(url_for("faculty_login"))
                if status != "approved":
                    flash("Faculty account pending admin approval.")
                    return redirect(url_for("faculty_login"))
                session.clear()
                session.update({"role": "faculty", "faculty_id": fac[0]["faculty_id"]})
                return redirect(url_for("faculty_dashboard"))
        flash("Invalid Faculty ID/Email or Password.")
    return render_template("faculty.html")


@app.route("/faculty_dashboard")
@app.route("/facultydashboard")
def faculty_dashboard():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    b = _faculty_bundle(session["faculty_id"])
    if not b:
        session.clear()
        return redirect(url_for("faculty_login"))
    return render_template("facultydashboard.html", **b)


@app.route("/faculty_pages/<page>")
@app.route("/faculty_page/<page>")
def faculty_pages(page):
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    selected_dept = request.args.get("department")
    b = _faculty_bundle(session["faculty_id"], selected_dept=selected_dept)
    if not b:
        session.clear()
        return redirect(url_for("faculty_login"))
    return render_template("faculty_pages.html", page=page, **b)


@app.route("/faculty/update_student", methods=["POST"])
def faculty_update_student():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    sid = request.form.get("student_id", "").strip().upper()
    dept = request.form.get("department", "").strip()
    name = request.form.get("name", "").strip()
    email = request.form.get("email", "").strip()
    att = float(request.form.get("attendance_pct") or 0)
    cgpa = request.form.get("cgpa", "").strip()
    fee_status = request.form.get("fee_status", "").strip()
    hall_ticket = request.form.get("hall_ticket_status", "").strip()
    exec_db(
        "UPDATE students SET name=?, email=?, attendance_pct=?, cgpa=?, fee_status=?, "
        "hall_ticket_status=COALESCE(NULLIF(?, ''), hall_ticket_status) WHERE student_id=?",
        (name, email, att, cgpa, fee_status, hall_ticket, sid),
    )
    flash(f"Updated profile for {sid}.")
    return redirect(url_for("faculty_pages", page="students", department=dept))


@app.route("/faculty/save_attendance", methods=["POST"])
def faculty_save_attendance():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    dept = request.form.get("department", "").strip()
    att_date = request.form.get("attendance_date", "").strip()
    subject = request.form.get("subject_name", "").strip()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    students = q_all("SELECT student_id, name FROM students WHERE UPPER(TRIM(department))=UPPER(TRIM(?))", (dept,))

    for s in students:
        sid = s["student_id"]
        status = request.form.get(f"status_{sid}", "Present")
        exec_db(
            """
            INSERT INTO faculty_attendance_log
                (department, subject_name, attendance_date, student_id, status, marked_by, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(department, subject_name, attendance_date, student_id)
            DO UPDATE SET status=excluded.status, marked_by=excluded.marked_by, created_at=excluded.created_at
            """,
            (dept, subject, att_date, sid, status, session["faculty_id"], now_str),
        )
        logs = q_all(
            "SELECT status FROM faculty_attendance_log WHERE student_id=? AND subject_name=?",
            (sid, subject),
        )
        if logs:
            pct = round(sum(100.0 for r in logs if r["status"] == "Present") / len(logs), 2)
            existing = q_all("SELECT id FROM subject_attendance WHERE student_id=? AND subject_name=?", (sid, subject))
            if existing:
                exec_db("UPDATE subject_attendance SET attendance_pct=? WHERE id=?", (pct, existing[0]["id"]))
            else:
                exec_db(
                    "INSERT INTO subject_attendance (student_id, student_name, department, subject_name, attendance_pct) VALUES (?,?,?,?,?)",
                    (sid, s["name"], dept, subject, pct),
                )
            all_stu = q_all("SELECT attendance_pct FROM subject_attendance WHERE student_id=?", (sid,))
            if all_stu:
                avg_pct = round(sum(float(r["attendance_pct"] or 0) for r in all_stu) / len(all_stu), 2)
                exec_db("UPDATE students SET attendance_pct=? WHERE student_id=?", (avg_pct, sid))

    flash(f"Attendance saved for {dept} ({att_date}).")
    return redirect(url_for("faculty_pages", page="attendance", department=dept))


@app.route("/faculty/save_results", methods=["POST"])
def faculty_save_results():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    dept = request.form.get("department", "").strip()
    exam_name = request.form.get("exam_name", "").strip()
    subject_name = request.form.get("subject_name", exam_name or "General").strip()
    students = q_all("SELECT student_id, name FROM students WHERE UPPER(TRIM(department))=UPPER(TRIM(?))", (dept,))

    for s in students:
        sid = s["student_id"]
        internal = float(request.form.get(f"internal_{sid}") or 0)
        result_val = request.form.get(f"result_{sid}", "").strip()
        try:
            exam_num = float(result_val)
        except ValueError:
            exam_num = 0.0

        existing = q_all(
            "SELECT id FROM marks_results WHERE student_id=? AND UPPER(TRIM(subject_name))=UPPER(TRIM(?))",
            (sid, subject_name),
        )
        if existing:
            exec_db(
                "UPDATE marks_results SET internal_marks=?, exam_marks=? WHERE id=?",
                (internal, exam_num, existing[0]["id"]),
            )
        else:
            exec_db(
                "INSERT INTO marks_results (student_id, student_name, department, subject_name, internal_marks, exam_marks) VALUES (?,?,?,?,?,?)",
                (sid, s["name"], dept, subject_name, internal, exam_num),
            )
        exec_db(
            "UPDATE students SET avg_internal=?, exam_result=? WHERE student_id=?",
            (internal, f"{exam_name}: {result_val}" if exam_name and result_val else result_val, sid),
        )
    flash(f"Exam results saved for {dept}.")
    return redirect(url_for("faculty_pages", page="results", department=dept))


@app.route("/faculty/update_fees", methods=["POST"])
def faculty_update_fees():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    sid = request.form.get("student_id", "").strip().upper()
    dept = request.form.get("department", "").strip()
    fee_status = request.form.get("fee_status", "").strip()
    pending_amt = float(request.form.get("pending_amount") or 0)
    hall_ticket = request.form.get("hall_ticket_status", "").strip()
    exec_db(
        "UPDATE students SET fee_status=?, pending_fee_amount=?, "
        "hall_ticket_status=COALESCE(NULLIF(?, ''), hall_ticket_status) WHERE student_id=?",
        (fee_status, pending_amt, hall_ticket, sid),
    )
    flash(f"Fees updated for {sid}.")
    return redirect(url_for("faculty_pages", page="fees", department=dept))


@app.route("/faculty/update_student_timetable", methods=["POST"])
def faculty_update_student_timetable():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    row_id = request.form.get("id")
    dept = request.form.get("department", "").strip()
    exec_db(
        "UPDATE student_timetable SET p1=?, p2=?, p3=?, lunch=?, p4=?, p5=? WHERE id=?",
        (
            request.form.get("p1", "").strip(),
            request.form.get("p2", "").strip(),
            request.form.get("p3", "").strip(),
            request.form.get("lunch", "").strip(),
            request.form.get("p4", "").strip(),
            request.form.get("p5", "").strip(),
            row_id,
        ),
    )
    flash("Student timetable updated.")
    return redirect(url_for("faculty_pages", page="timetable", department=dept))


@app.route("/faculty/reassign_query", methods=["POST"])
def faculty_reassign_query():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    qid = request.form.get("query_id")
    target_email = request.form.get("target_faculty_email", "").strip().lower()
    fac = q_all("SELECT * FROM faculty WHERE LOWER(email)=? LIMIT 1", (target_email,))
    if fac:
        exec_db(
            "UPDATE student_queries SET assigned_faculty_email=?, assigned_faculty_name=?, "
            "forwarded_to_hod=0, status='Assigned to Faculty' WHERE query_id=?",
            (fac[0]["email"], fac[0]["name"], qid),
        )
        flash(f"Query re-assigned to {fac[0]['name']}.")
    return redirect(url_for("faculty_pages", page="queries"))


@app.route("/faculty/reply_query", methods=["POST"])
def faculty_reply_query():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    qid = request.form.get("query_id")
    reply = request.form.get("reply", "").strip()
    if reply:
        exec_db(
            "UPDATE student_queries SET reply=?, status='Resolved', replied_at=? WHERE query_id=?",
            (reply, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), qid),
        )
        flash("Reply sent to student.")
    return redirect(url_for("faculty_pages", page="queries"))


@app.route("/faculty/post_assignment", methods=["POST"])
def faculty_post_assignment():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    dept = request.form.get("department", "").strip()
    subject_name = request.form.get("subject_name", "").strip()
    title = request.form.get("title", "").strip()
    description = request.form.get("description", "").strip()
    due_date = request.form.get("due_date", "").strip()
    if dept and title:
        exec_db(
            "INSERT INTO department_assignments (department, subject_name, title, description, due_date, posted_by, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (dept, subject_name, title, description, due_date, session["faculty_id"], datetime.now().strftime("%Y-%m-%d %H:%M")),
        )
        flash("Assignment posted.")
    return redirect(url_for("faculty_pages", page="assignments", department=dept))


@app.route("/faculty/delete_assignment/<int:assignment_id>", methods=["POST"])
def faculty_delete_assignment(assignment_id):
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    exec_db("DELETE FROM department_assignments WHERE id=?", (assignment_id,))
    flash("Assignment deleted.")
    return redirect(url_for("faculty_pages", page="assignments"))


@app.route("/faculty_logout")
def faculty_logout():
    session.clear()
    return redirect(url_for("faculty_login"))


@app.route("/admin", methods=["GET", "POST"])
@app.route("/admin_login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        admin_id = (
            request.form.get("admin_id")
            or request.form.get("username")
            or request.form.get("email")
            or ""
        ).strip().upper()
        password = (request.form.get("password") or "").strip()
        if admin_id in ADMIN_IDS and password == ADMIN_PASSWORD:
            session.clear()
            session.update({"role": "admin", "admin_id": admin_id, "admin_user": admin_id})
            return redirect(url_for("admin_dashboard"))
        flash("Invalid Admin ID or Password.")
    return render_template("admin.html")


def _build_report_groups(queries):
    grouped = defaultdict(lambda: {"topic": "", "count": 0, "pending": 0, "depts": []})
    by_dept_topic = defaultdict(lambda: defaultdict(int))
    dept_totals = defaultdict(int)

    for q in queries:
        topic = (q.get("subject") or "General Query").strip()
        dept = (q.get("department") or "General").strip()
        status = (q.get("status") or "").strip().lower()
        key = topic.lower()
        g = grouped[key]
        g["topic"] = topic
        g["count"] += 1
        if status != "resolved":
            g["pending"] += 1
        g["depts"].append(dept)
        by_dept_topic[dept][topic] += 1
        dept_totals[dept] += 1

    query_groups = sorted(grouped.values(), key=lambda x: (-x["count"], x["topic"]))
    escalation_rows = []
    for dept, total in sorted(dept_totals.items()):
        top_topic, top_count = max(by_dept_topic[dept].items(), key=lambda kv: kv[1])
        escalation_rows.append({
            "department": dept,
            "top_topic": top_topic,
            "top_count": top_count,
            "total_queries": total,
        })
    return query_groups, escalation_rows


def _admin_context(page="dashboard"):
    students = q_all("SELECT * FROM students ORDER BY student_id")
    faculty = q_all("SELECT * FROM faculty ORDER BY faculty_id")
    queries = q_all(
        "SELECT q.*, s.name AS student_name FROM student_queries q "
        "LEFT JOIN students s ON q.student_id = s.student_id ORDER BY q.query_id DESC"
    )
    visible_queries = [q for q in queries if not q.get("hidden_from_dash")]
    dashboard_queries = [q for q in visible_queries if (q.get("status") or "").lower() != "resolved"]
    announcements = q_all("SELECT * FROM app_announcements ORDER BY id DESC")
    events = q_all("SELECT * FROM app_events ORDER BY id DESC")
    assignments = q_all("SELECT * FROM department_assignments ORDER BY id DESC")
    submissions = q_all("SELECT * FROM assignment_submissions ORDER BY id DESC")
    pending_faculty = [f for f in faculty if (f.get("status") or "").strip().lower() == "pending"]
    approved_faculty = [f for f in faculty if (f.get("status") or "").strip().lower() == "approved"]
    query_groups, escalation_rows = _build_report_groups(queries)

    dept_counts = defaultdict(int)
    for s in students:
        dept_counts[s["department"]] += 1

    return {
        "page": page,
        "admin_id": session.get("admin_id", "ADM001"),
        "students": students,
        "faculty": faculty,
        "total_students": len(students),
        "total_faculty": len(faculty),
        "pending_faculty": pending_faculty,
        "approved_faculty": approved_faculty,
        "queries": queries,
        "dashboard_queries": dashboard_queries,
        "all_queries": queries,
        "query_groups": query_groups,
        "escalation_rows": escalation_rows,
        "announcements": announcements,
        "events": events,
        "assignments": assignments,
        "submissions": submissions,
        "dept_labels": list(dept_counts.keys()),
        "dept_values": list(dept_counts.values()),
        "open_queries": sum(1 for q in queries if (q.get("status") or "").lower() != "resolved"),
    }


@app.route("/admin_dashboard")
def admin_dashboard():
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    return render_template("admindashboard.html", **_admin_context("dashboard"))


@app.route("/admin_pages/<page>")
@app.route("/admin_page/<page>")
def admin_pages(page):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    ctx = _admin_context(page)
    if page == "dashboard":
        return render_template("admindashboard.html", **ctx)
    return render_template("admin_pages.html", **ctx)


@app.route("/admin/faculty_action/<email>/<action>")
def faculty_action(email, action):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    new_status = "Approved" if action.lower() == "approve" else "Rejected"
    exec_db("UPDATE faculty SET status=? WHERE LOWER(email)=?", (new_status, email.strip().lower()))
    flash(f"Faculty {email} marked as {new_status}.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/approve_faculty/<fid>", methods=["POST"])
def approve_faculty(fid):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    exec_db("UPDATE faculty SET status='Approved' WHERE faculty_id=?", (fid.strip().upper(),))
    flash(f"Faculty {fid} approved.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/reject_faculty/<fid>", methods=["POST"])
def reject_faculty(fid):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    exec_db("UPDATE faculty SET status='Rejected' WHERE faculty_id=?", (fid.strip().upper(),))
    flash(f"Faculty {fid} rejected.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/assign_query", methods=["POST"])
@app.route("/admin/assign_query/<int:qid>", methods=["POST"])
def assign_query(qid=None):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    qid_val = qid or request.form.get("query_id")
    if not qid_val:
        flash("Select a query to assign.")
        return redirect(url_for("admin_dashboard"))

    q_rows = q_all("SELECT department FROM student_queries WHERE query_id=?", (qid_val,))
    dept = (request.form.get("department") or (q_rows[0]["department"] if q_rows else "")).strip()
    email = (request.form.get("faculty_email") or "").strip().lower()
    fac_name = (request.form.get("faculty_name") or "").strip()

    if email:
        fac = q_all("SELECT * FROM faculty WHERE LOWER(email)=?", (email,))
        if fac:
            exec_db(
                "UPDATE student_queries SET assigned_faculty_email=?, assigned_faculty_name=?, forwarded_to_hod=0, status='Assigned' WHERE query_id=?",
                (email, fac[0]["name"], qid_val),
            )
            flash(f"Query #{qid_val} assigned to {fac[0]['name']}.")
            return redirect(url_for("admin_dashboard"))

    if fac_name:
        fac = q_all("SELECT * FROM faculty WHERE LOWER(TRIM(name))=LOWER(TRIM(?)) LIMIT 1", (fac_name,))
        if fac:
            exec_db(
                "UPDATE student_queries SET assigned_faculty_email=?, assigned_faculty_name=?, forwarded_to_hod=0, status='Assigned' WHERE query_id=?",
                (fac[0]["email"], fac[0]["name"], qid_val),
            )
            flash(f"Query #{qid_val} assigned to {fac[0]['name']}.")
            return redirect(url_for("admin_dashboard"))

    hod = _get_hod_for_department(dept)
    if hod:
        exec_db(
            "UPDATE student_queries SET assigned_faculty_email=?, assigned_faculty_name=?, forwarded_to_hod=1, status='Forwarded to HOD' WHERE query_id=?",
            (hod["email"], hod["name"], qid_val),
        )
        flash(f"Query #{qid_val} forwarded to {dept} HOD ({hod['name']}).")
    else:
        exec_db(
            "UPDATE student_queries SET forwarded_to_hod=1, status='Forwarded to HOD' WHERE query_id=?",
            (qid_val,),
        )
        flash(f"Query #{qid_val} marked as forwarded to {dept} HOD.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/update_student", methods=["POST"])
def update_student():
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    sid = request.form.get("student_id", "").strip().upper()
    att = float(request.form.get("attendance_pct") or 0)
    cgpa = request.form.get("cgpa", "").strip()
    fee_status = request.form.get("fee_status", "").strip()
    exec_db(
        "UPDATE students SET attendance_pct=?, cgpa=?, fee_status=? WHERE student_id=?",
        (att, cgpa, fee_status, sid),
    )
    flash(f"Updated student {sid}.")
    return redirect(url_for("admin_pages", page="students"))


@app.route("/admin/update_faculty", methods=["POST"])
def update_faculty():
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    old_fid = request.form.get("old_faculty_id", "").strip().upper()
    new_fid = request.form.get("faculty_id", old_fid).strip().upper()
    name = request.form.get("name", "").strip()
    dept = request.form.get("department", "").strip()
    desig = request.form.get("designation", "").strip()
    email = request.form.get("email", "").strip().lower()
    is_hod = 1 if "HOD" in desig.upper() else 0
    exec_db(
        "UPDATE faculty SET faculty_id=?, name=?, department=?, designation=?, email=?, is_hod=? WHERE faculty_id=?",
        (new_fid, name, dept, desig, email, is_hod, old_fid),
    )
    flash(f"Updated faculty {new_fid}.")
    return redirect(url_for("admin_pages", page="faculty"))


@app.route("/admin/event", methods=["POST"])
@app.route("/post_event", methods=["POST"])
@app.route("/admin/add_event", methods=["POST"])
def add_event():
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    n = request.form.get("event_name", "").strip()
    d = request.form.get("event_date", "").strip()
    v = request.form.get("venue", "").strip()
    desc = request.form.get("description", "").strip()
    if n:
        exec_db(
            "INSERT INTO app_events (event_name, description, event_date, venue) VALUES (?,?,?,?)",
            (n, desc, d, v),
        )
        flash("Event posted.")
    return redirect(url_for("admin_pages", page="events"))


@app.route("/admin/delete_event/<int:event_id>", methods=["POST"])
def delete_event(event_id):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    exec_db("DELETE FROM app_events WHERE id=?", (event_id,))
    flash("Event deleted.")
    return redirect(url_for("admin_pages", page="events"))


@app.route("/admin/announcement", methods=["POST"])
@app.route("/post_announcement", methods=["POST"])
def post_announcement():
    role = session.get("role")
    if role not in ("admin", "faculty"):
        return redirect(url_for("admin_login"))
    title = request.form.get("title", "").strip()
    message = request.form.get("message", "").strip()
    if title and message:
        posted_by_name = session.get("admin_id", "Admin") if role == "admin" else (
            (q_all("SELECT name FROM faculty WHERE faculty_id=?", (session.get("faculty_id"),)) or [{"name": "Faculty"}])[0]["name"]
        )
        exec_db(
            "INSERT INTO app_announcements (title, message, posted_by_role, posted_by_name, created_at) VALUES (?,?,?,?,?)",
            (title, message, role, posted_by_name, datetime.now().strftime("%Y-%m-%d %H:%M")),
        )
        flash("Announcement posted.")
    return redirect(url_for("faculty_dashboard") if role == "faculty" else url_for("admin_pages", page="announcements"))


@app.route("/admin/delete_announcement/<int:ann_id>", methods=["POST"])
def delete_announcement(ann_id):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    exec_db("DELETE FROM app_announcements WHERE id=?", (ann_id,))
    flash("Announcement deleted.")
    return redirect(url_for("admin_pages", page="announcements"))


@app.route("/admin/assignment", methods=["POST"])
@app.route("/faculty/assignment", methods=["POST"])
def post_assignment():
    role = session.get("role")
    if role not in ("admin", "faculty"):
        return redirect(url_for("admin_login"))
    dept = request.form.get("department", "").strip()
    subject_name = request.form.get("subject_name", "").strip()
    title = request.form.get("title", "").strip()
    description = request.form.get("description", "").strip()
    due_date = request.form.get("due_date", "").strip()
    posted_by = session.get("admin_id", "admin") if role == "admin" else session.get("faculty_id", "faculty")
    if dept and title:
        exec_db(
            "INSERT INTO department_assignments (department, subject_name, title, description, due_date, posted_by, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (dept, subject_name, title, description, due_date, posted_by, datetime.now().strftime("%Y-%m-%d %H:%M")),
        )
        flash(f"Assignment posted for {dept} students.")
    return redirect(url_for("faculty_dashboard") if role == "faculty" else url_for("admin_dashboard"))


@app.route("/admin/reply_query/<int:qid>", methods=["POST"])
def admin_reply_query(qid):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    reply = request.form.get("reply", "").strip()
    if reply:
        exec_db(
            "UPDATE student_queries SET reply=?, status='Resolved', replied_at=? WHERE query_id=?",
            (reply, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), qid),
        )
        flash(f"Reply saved for Query #{qid}.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/hide_query/<int:qid>", methods=["POST"])
def hide_query(qid):
    if session.get("role") != "admin":
        return redirect(url_for("admin_login"))
    exec_db("UPDATE student_queries SET hidden_from_dash=1 WHERE query_id=?", (qid,))
    flash(f"Query #{qid} hidden from dashboard.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin_logout")
def admin_logout():
    session.clear()
    return redirect(url_for("admin_login"))

# ===== FACULTY FIX : paste this in app.py, just ABOVE  initialize_database()  =====

def _num(value, default=0.0):
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def _clean_name(value):
    # "Dr. Ramesh Babu" and "ramesh babu" are treated as the same name
    value = re.sub(r"^\s*(dr|prof|mrs|mr|ms)\b\.?", "", (value or "").lower())
    return re.sub(r"[^a-z0-9]", "", value)


# ---- extra data needed by the faculty templates ----
_old_faculty_bundle = _faculty_bundle


def _faculty_bundle(fid, selected_dept=None):
    b = _old_faculty_bundle(fid, selected_dept)
    if not b:
        return None
    b["faculty_timetables"] = b["faculty_timetable"]
    b["student_timetables"] = b["timetable_rows_raw"]
    b["today_date"] = datetime.now().strftime("%Y-%m-%d")
    for s in b["students"]:
        s["pending_amount"] = s.get("pending_fee_amount") or 0
    names = {s["student_id"]: s["name"] for s in b["all_students"]}
    for sub in b["submissions"]:
        sub["student_name"] = names.get(sub["student_id"])
        sub["uploaded_file"] = sub.get("file_name")
    for a in b["assignments"]:
        a["submissions"] = [x for x in b["submissions"] if x["assignment_id"] == a["id"]]
    return b


# ---- signup: ID + Name + Department must match ----
def _faculty_signup_new():
    if request.method != "POST":
        return render_template("faculty_signup.html")
    fid = request.form.get("faculty_id", "").strip().upper()
    name = request.form.get("name", "").strip()
    dept = request.form.get("department", "").strip()
    phone = request.form.get("phone", "").strip()
    pw = request.form.get("password", "")
    rows = q_all("SELECT * FROM faculty WHERE faculty_id=?", (fid,))
    fac = rows[0] if rows else None
    if (not fac or _clean_name(fac["name"]) != _clean_name(name)
            or _norm_dept(fac["department"]) != _norm_dept(dept)):
        flash("Faculty ID, Name, and Department do not match database.")
        return redirect(url_for("faculty_signup"))
    status = (fac.get("status") or "").strip().lower()
    if status == "rejected":
        flash("Your registration was rejected by Admin. Re-signup is not allowed.")
        return redirect(url_for("faculty_signup"))
    if fac.get("password_hash") and status in ("pending", "approved"):
        flash("Account already exists. Please login (or wait for Admin approval).")
        return redirect(url_for("faculty_login"))
    exec_db(
        "UPDATE faculty SET password_hash=?, phone=COALESCE(NULLIF(?, ''), phone), status='Pending' WHERE faculty_id=?",
        (generate_password_hash(pw), phone, fid),
    )
    _sync_accounts_json("faculty", fid, {"name": fac["name"], "department": fac["department"], "status": "Pending"})
    flash("Faculty registration submitted for Admin approval.")
    return redirect(url_for("faculty_login"))


# ---- student details + fees update ----
def _faculty_update_student_new():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    f = request.form
    sid = f.get("student_id", "").strip().upper()
    dept = f.get("department", "").strip()
    rows = q_all("SELECT * FROM students WHERE student_id=?", (sid,))
    if not rows:
        flash("Student not found.")
        return redirect(url_for("faculty_pages", page="students", department=dept))
    old = rows[0]

    def keep(key):
        return f.get(key, "").strip() or old.get(key)

    fee = keep("fee_status")
    pending = f.get("pending_amount", f.get("pending_fee_amount"))
    pending = _num(pending, old.get("pending_fee_amount") or 0)
    if (fee or "").lower() == "paid":
        pending = 0
    exec_db(
        "UPDATE students SET name=?, email=?, attendance_pct=?, cgpa=?, fee_status=?, "
        "pending_fee_amount=?, hall_ticket_status=? WHERE student_id=?",
        (keep("name"), keep("email"), _num(f.get("attendance_pct"), old.get("attendance_pct")),
         keep("cgpa"), fee, pending, keep("hall_ticket_status"), sid),
    )
    flash(f"Updated {sid}.")
    return redirect(request.referrer or url_for("faculty_pages", page="students", department=dept))


# ---- results: only changed numeric marks are saved ----
def _faculty_save_results_new():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    dept = request.form.get("department", "").strip()
    fac = q_all("SELECT assigned_subjects FROM faculty WHERE faculty_id=?", (session["faculty_id"],))
    subject = (fac[0]["assigned_subjects"] or "").split(",")[0].strip() if fac else ""
    if not subject:
        flash("No subject assigned to you.")
        return redirect(url_for("faculty_pages", page="results", department=dept))
    code = subject.split("-")[0].strip()
    saved = 0
    for s in q_all("SELECT * FROM students WHERE UPPER(TRIM(department))=UPPER(TRIM(?))", (dept,)):
        sid = s["student_id"]
        result = request.form.get(f"result_{sid}", "").strip()
        marks = _num(result, None)
        if marks is None or result == str(s.get("exam_result") or ""):
            continue
        row = q_all(
            "SELECT * FROM marks_results WHERE student_id=? AND subject_name LIKE ?", (sid, code + "%")
        )
        if not row:
            continue
        internal = request.form.get(f"internal_{sid}", "")
        # the box is pre-filled with the average, so keep the old mark if untouched
        if _num(internal, None) in (None, _num(s.get("avg_internal"), None)):
            internal = row[0]["internal_marks"]
        exec_db(
            "UPDATE marks_results SET internal_marks=?, exam_marks=? WHERE id=?",
            (_num(internal), marks, row[0]["id"]),
        )
        saved += 1
    flash(f"{subject}: results saved for {saved} student(s).")
    return redirect(url_for("faculty_pages", page="results", department=dept))


# ---- THE MISSING ROUTE (this is why the dashboard did not open) ----
@app.route("/faculty/post_announcement", methods=["POST"])
def faculty_post_announcement():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    return post_announcement()


# replace only these three faculty views; student and admin are untouched
app.view_functions["faculty_signup"] = _faculty_signup_new
app.view_functions["faculty_update_student"] = _faculty_update_student_new
app.view_functions["faculty_save_results"] = _faculty_save_results_new
# ===== END FACULTY FIX =====
@app.before_request
def own_department_students_only():
    if request.path != "/faculty/update_student" or session.get("role") != "faculty":
        return None
    me = q_all("SELECT department FROM faculty WHERE faculty_id=?", (session.get("faculty_id"),))
    sid = request.form.get("student_id", "").strip().upper()
    stu = q_all("SELECT department FROM students WHERE student_id=?", (sid,))
    if me and stu and _norm_dept(me[0]["department"]) != _norm_dept(stu[0]["department"]):
        return "Not allowed: other department student", 403
FAILED_LOGINS = {}
LOGIN_PATHS = {"/student", "/student_login", "/faculty", "/faculty_login", "/admin", "/admin_login"}

def _login_key():
    f = request.form
    who = (f.get("student_id") or f.get("reg_no") or f.get("faculty_id")
           or f.get("admin_id") or f.get("username") or f.get("email") or "")
    return (request.remote_addr, who.strip().upper())

@app.before_request
def block_many_wrong_logins():
    if request.method == "POST" and request.path in LOGIN_PATHS:
        count, last = FAILED_LOGINS.get(_login_key(), (0, datetime.now()))
        if count >= 5:
            if (datetime.now() - last).total_seconds() < 300:
                return "Too many wrong attempts. Try after 5 minutes.", 429
            FAILED_LOGINS.pop(_login_key(), None)

@app.after_request
def count_wrong_logins(response):
    if request.method == "POST" and request.path in LOGIN_PATHS:
        if response.status_code == 200:
            count, _ = FAILED_LOGINS.get(_login_key(), (0, None))
            FAILED_LOGINS[_login_key()] = (count + 1, datetime.now())
        elif response.status_code == 302:
            FAILED_LOGINS.pop(_login_key(), None)
    return response
_bundle_before_marks = _faculty_bundle

def _my_marks(fid, sid):
    fac = q_all("SELECT assigned_subjects FROM faculty WHERE faculty_id=?", (fid,))
    code = (fac[0]["assigned_subjects"] or "").split("-")[0].strip() if fac else ""
    rows = q_all("SELECT * FROM marks_results WHERE student_id=? AND subject_name LIKE ?", (sid, code + "%"))
    return rows[0] if code and rows else None

def _faculty_bundle(fid, selected_dept=None):
    b = _bundle_before_marks(fid, selected_dept)
    if b:
        for s in b["students"]:
            m = _my_marks(fid, s["student_id"])
            s["avg_internal"] = m["internal_marks"] if m else ""
            s["exam_result"] = m["exam_marks"] if m else ""
    return b

def _save_my_marks():
    if session.get("role") != "faculty":
        return redirect(url_for("faculty_login"))
    dept = request.form.get("department", "").strip()
    saved = skipped = 0
    for s in q_all("SELECT student_id FROM students WHERE UPPER(TRIM(department))=UPPER(TRIM(?))", (dept,)):
        sid = s["student_id"]
        m = _my_marks(session["faculty_id"], sid)
        if not m:
            continue
        internal = _num(request.form.get(f"internal_{sid}"), m["internal_marks"])
        exam = _num(request.form.get(f"result_{sid}"), m["exam_marks"])
        if (internal, exam) == (m["internal_marks"], m["exam_marks"]):
            continue
        if not (0 <= internal <= 40 and 0 <= exam <= 60):
            skipped += 1
            continue
        exec_db("UPDATE marks_results SET internal_marks=?, exam_marks=? WHERE id=?", (internal, exam, m["id"]))
        saved += 1
    flash(f"Marks saved: {saved}. Skipped (out of range): {skipped}.")
    return redirect(url_for("faculty_pages", page="results", department=dept))

app.view_functions["faculty_save_results"] = _save_my_marks
initialize_database()

if __name__ == "__main__":
    from waitress import serve
    serve(app, host="0.0.0.0", port=5000)
