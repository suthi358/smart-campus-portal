import re
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path

import joblib

BASE = Path(__file__).resolve().parent
DB_FILE = BASE / "smart_campus.db"
MODEL_FILE = BASE / "intent_model.pkl"
DAYS = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday"]
REFUSE = "This is not related to the college."

# the question must also contain a matching word, so off-topic text is refused
GATE = {
    "hod": r"\bhod\b|\bhead", "staff": r"staff|faculty|teacher|teaches|professor|lecturer",
    "subjects": r"subject|syllabus", "timetable": r"time ?table|class|period|lunch|schedule|subject at",
    "marks": r"mark|result|internal|did i pass", "attendance": r"attendance|classes did i|miss",
    "fees": r"\bfees?\b|payment|pending amount", "cgpa": r"c?gpa", "hall_ticket": r"hall ?ticket",
    "assignment": r"assign|assignmnt|homework", "query": r"quer|complaint", "exam_date": r"exam",
    "event": r"event|symposium|fest|cultural|sports|function|workshop",
    "announcement": r"announce|notice|news|circular|update|holiday",
    "greeting": r"^(hi+|hello|hey|vanakkam|good (morning|evening))( there)?$",
}

model = joblib.load(MODEL_FILE)


def norm(text):
    return " ".join(re.sub(r"[^\w:\- ]", " ", str(text).lower()).split())


def q(sql, params=()):
    con = sqlite3.connect(DB_FILE)
    con.row_factory = sqlite3.Row
    rows = [dict(r) for r in con.execute(sql, params).fetchall()]
    con.close()
    return rows


def has(text, phrase):
    phrase = norm(phrase)
    return bool(phrase) and f" {phrase} " in f" {text} "


def clean_name(name):
    return re.sub(r"^(dr|prof|mrs|mr|ms) ", "", norm(name))


def lines(items, empty):
    return "\n".join(items) if items else empty


def singular(text):
    return " ".join(w[:-1] if len(w) > 3 and w.endswith("s") else w for w in text.split())


def mentions(text, subject):
    name = re.sub(r"\(.*?\)", "", str(subject))
    code, _, title = name.partition("-")
    if not title:
        code, title = "", name
    words = [w for w in norm(title).split() if w not in ("and", "of")]
    keys = [norm(code), singular(norm(title))]
    if len(words) > 1:
        keys.append("".join(w[0] for w in words))
    return any(has(singular(text), k) or has(text, k) for k in keys if k)


def pick_subject(text, rows):
    found = [r for r in rows if mentions(text, r["subject_name"])]
    return found or rows


def events(rows):
    return lines([f"{e['event_name']} - {e['event_date']}, {e['venue']}. {e['description'] or ''}"
                  for e in rows], "No events posted yet.")


def notices(rows):
    return lines([f"{a['title']}: {a['message']} ({a['created_at']})" for a in rows],
                 "No announcements posted yet.")


def timetable(text, dept):
    rows = q("SELECT * FROM student_timetable WHERE UPPER(TRIM(department))=UPPER(?)", (dept,))
    now = datetime.now()
    if re.search(r"week", text):
        days = DAYS
    else:
        days = [d for d in DAYS if d in text]
        if not days:
            offset = 1 if re.search(r"tomorrow|naalai|nalaiku", text) else 0
            days = [(now + timedelta(days=offset)).strftime("%A").lower()]
    slots = [("09-10", "p1"), ("10-11", "p2"), ("11-12", "p3"), ("12-1", "lunch"),
             ("1-2", "p4"), ("Next", "p5")]
    out = []
    for r in rows:
        if r["day"].lower() in days:
            out.append(r["day"] + ": " + " | ".join(f"{t} {r[k]}" for t, k in slots if r[k]))
    return lines(out, "No class found for that day.")


def answer_question(question, student_id):
    text = norm(question)
    if not text:
        return "Please type your question."
    other = [s for s in re.findall(r"\bstu\w*\d+", text) if s != student_id.lower()]
    if other:
        return "I can show only your own details."

    probs = model.predict_proba([text])[0]
    intent = model.classes_[probs.argmax()]

    stu = q("SELECT * FROM students WHERE student_id=?", (student_id,))
    if not stu:
        return "Student record not found."
    stu = stu[0]
    faculty = q("SELECT * FROM faculty")
    all_events = q("SELECT * FROM app_events ORDER BY id DESC")
    all_notices = q("SELECT * FROM app_announcements ORDER BY id DESC")

    # exact names from the database come first
    for f in faculty:
        if has(text, clean_name(f["name"])):
            return (f"{f['name']}, {f['designation']}, {f['department']}\n"
                    f"Email: {f['email']}\nSubjects: {f['assigned_subjects']}")
    named_events = [e for e in all_events if has(text, e["event_name"])]
    if named_events:
        return events(named_events)
    named_notices = [a for a in all_notices if has(text, a["title"])]
    if named_notices:
        return notices(named_notices)

    if re.search(GATE["staff"] + r"|\bsir\b|mam", text):
        own = [f for f in faculty if norm(f["department"]) == norm(stu["department"])]
        found = [f"{f['name']} - {f['email']}" for f in own
                 if any(mentions(text, x) for x in str(f["assigned_subjects"]).split(","))]
        if found:
            return "\n".join(found)

    if intent not in GATE or probs.max() < 0.3 or not re.search(GATE[intent], text):
        return REFUSE

    depts = sorted({f["department"] for f in faculty if f["department"]}, key=len, reverse=True)
    dept = next((d for d in depts if has(text, d)), stu["department"] or "")
    staff = [f for f in faculty if norm(f["department"]) == norm(dept)]
    mine = (student_id,)

    if intent == "greeting":
        return "Hi! Ask me about your college."
    if intent == "hod":
        return lines([f"{f['name']} - {f['email']}" for f in staff
                      if f["is_hod"] or "HOD" in str(f["designation"]).upper()],
                     f"HOD not found for {dept}.")
    if intent == "staff":
        return lines([f"{f['name']} - {f['designation']}" for f in staff], f"No staff found for {dept}.")
    if intent == "subjects":
        rows = q("SELECT DISTINCT subject_name FROM subject_attendance "
                 "WHERE UPPER(TRIM(department))=UPPER(?)", (dept,))
        return lines([r["subject_name"] for r in rows], "No subjects found.")
    if intent == "timetable":
        return timetable(text, dept)
    if intent == "marks":
        rows = pick_subject(text, q("SELECT * FROM marks_results WHERE student_id=?", mine))
        return lines([f"{r['subject_name']}: internal {r['internal_marks']}, exam {r['exam_marks']}"
                      for r in rows], "No marks entered yet.")
    if intent == "attendance":
        rows = pick_subject(text, q("SELECT * FROM subject_attendance WHERE student_id=?", mine))
        return lines([f"{r['subject_name']}: {r['attendance_pct']}%" for r in rows]
                     + [f"Overall: {stu['attendance_pct']}%"], "")
    if intent == "fees":
        return f"Fee status: {stu['fee_status']}. Pending amount: {stu['pending_fee_amount'] or 0}"
    if intent == "cgpa":
        return f"Your CGPA: {stu['cgpa'] or 'not available'}"
    if intent == "hall_ticket":
        return f"Hall ticket status: {stu['hall_ticket_status'] or 'not available'}"
    if intent == "assignment":
        rows = q("SELECT d.* FROM department_assignments d LEFT JOIN assignment_completions c "
                 "ON c.assignment_id=d.id AND c.student_id=? WHERE COALESCE(c.completed,0)=0 "
                 "AND UPPER(TRIM(d.department)) IN (UPPER(?),'ALL')",
                 (student_id, stu["department"]))
        return lines([f"{r['subject_name']}: {r['title']} (due {r['due_date']})" for r in rows],
                     "No pending assignments.")
    if intent == "query":
        rows = q("SELECT * FROM student_queries WHERE student_id=? ORDER BY query_id DESC LIMIT 3", mine)
        return lines([f"{r['subject']}: {r['status']}. {r['reply'] or ''}" for r in rows],
                     "You have no queries.")
    if intent == "exam_date":
        found = [a for a in all_notices if "exam" in f"{a['title']} {a['message']}".lower()]
        if found:
            return notices(found[:3])
        found = [e for e in all_events if "exam" in e["event_name"].lower()]
        return events(found) if found else "Exam date is not announced yet."
    if intent == "event":
        return events(all_events[:5])
    return notices(all_notices[:5])