import csv
import random
import re
import sqlite3
from pathlib import Path

import joblib
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import classification_report
from sklearn.model_selection import train_test_split
from sklearn.pipeline import make_pipeline, make_union

BASE = Path(__file__).resolve().parent
MODEL_FILE = BASE / "intent_model.pkl"
CSV_FILE = BASE / "intents.csv"
DAYS = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday"]
NEEDED = {"faculty", "students", "marks_results", "department_assignments",
          "app_events", "app_announcements"}

random.seed(42)


def norm(text):
    return " ".join(re.sub(r"[^\w:\- ]", " ", str(text).lower()).split())


def find_db():
    found = {}
    for name in ("smart_campus.db", "campus.db"):
        path = BASE / name
        if not path.exists():
            continue
        con = sqlite3.connect(path)
        tables = {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        con.close()
        if NEEDED <= tables:
            return path
        found[name] = sorted(tables)
    raise SystemExit(f"Thevaiyana tables illa. Irukkura tables: {found}")


TEMPLATES = {
    "hod": ["who is the hod of {dept}", "{dept} hod name", "head of {dept} department", "hod of {dept}",
            "who heads {dept}", "email of {dept} hod", "hod contact number {dept}", "{dept} department head"],
    "staff": ["staff of {dept}", "faculty list of {dept}", "who are the teachers in {dept}",
              "list the professors of {dept}", "{dept} faculty members", "who teaches in {dept}",
              "lecturers of {dept}", "staff names {dept}", "{dept} staff list", "faculty of {dept}"],
    "faculty_info": ["email of {name}", "phone number of {name}", "who is {name}", "details of {name}",
                     "contact {name}", "{name} designation", "what subjects does {name} handle",
                     "{name} email id", "which department is {name} in"],
    "subjects": ["subjects of {dept}", "what subjects are there in {dept}", "syllabus of {dept}",
                 "list subjects {dept}", "subject list for {dept}"],
    "timetable": ["{day} timetable", "timetable for {day}", "{day} class schedule", "what classes on {day}",
                  "{per} period on {day}", "{day} {per} period", "{day} {time}", "{time} class on {day}",
                  "{day} timetable of {dept}", "weekly timetable of {dept}", "my timetable",
                  "class timings {day}", "{day} lunch time", "which subject at {time}"],
    "marks": ["my marks", "{subj} mark", "what is the mark of {subj}", "exam mark of {subj}",
              "internal marks of {subj}", "my result in {subj}", "did i pass {subj}", "my exam results",
              "show my marks", "{subj} score", "whats the exam mark of {subj}", "enna mark vandhuchu"],
    "attendance": ["my attendance", "attendance of {subj}", "am i short in attendance",
                   "{subj} attendance percentage", "how many classes did i attend", "enna attendance irukku",
                   "subject wise attendance"],
    "fees": ["my fees status", "fees pending", "i paid my fees", "fee balance", "how much fee to pay",
             "i paid my fees partially", "fees kattiten", "is my fee paid", "payment status", "pending amount"],
    "cgpa": ["my cgpa", "what is my gpa", "cgpa please", "enna cgpa", "tell my cgpa"],
    "hall_ticket": ["hall ticket status", "can i download hall ticket", "is my hall ticket issued",
                    "hall ticket hold"],
    "assignment": ["assignments", "pending assignment", "{subj} assignment", "assignment of {dept}",
                   "any homework", "last date of assignment", "is there any pending assignment",
                   "assignments for {dept}", "assignmnt list", "what assignments are given"],
    "query": ["my query status", "did admin reply to my query", "check my complaint", "my queries",
              "reply to my query"],
    "exam_date": ["when is the exam", "exam date", "when does exam start", "exam timetable",
                  "exam schedule", "when will exams begin", "exam kab hai", "exam eppo varum",
                  "exam start date"],
    "event": ["events", "upcoming events", "any event this month", "{event} date", "college events list",
              "events in january", "{event} details"],
    "announcement": ["announcements", "latest notice", "any new announcement", "news", "college notices",
                     "circular", "{title} notice"],
    "general": ["tell me about {title}", "information about {title}", "{title} details", "what is {title}",
                "details of {event}", "what is {event}"],
    "greeting": ["hi", "hello", "hey", "good morning", "vanakkam", "hi there", "good evening"],
    "out_of_scope": [
        "what is the weather today", "who is the prime minister", "tell me a joke", "write a poem",
        "recipe for dosa", "who will win the match", "stock price of tcs", "how to learn guitar",
        "movie recommendation", "what is 10 into 5", "capital of india", "who is the cricket captain",
        "explain machine learning", "who discovered gravity", "how to make tea", "latest mobile phone price",
        "song recommendations", "translate hello to tamil", "what is bitcoin", "sing a song",
        "how to lose weight", "what is the time now", "solve 5 plus 7", "who are you", "what can you do",
        "write a story about dog", "best restaurant in chennai", "how to cook biryani",
        "population of china", "who is elon musk", "how to fix my laptop", "train ticket booking",
        "flight price to delhi", "what is love", "what is god",
    ],
}

PERIODS = ["1st", "2nd", "3rd", "4th", "first", "second", "third", "fourth"]
TIMES = ["09:00am", "10:00am", "11:00am", "12:00pm", "1:00pm", "12:00pm-01:00pm", "9am", "10am",
         "11am", "12pm", "1pm", "2pm", "11:00AM-12:00PM"]


def build_pools():
    con = sqlite3.connect(find_db())

    def col(sql):
        return [str(r[0]).strip() for r in con.execute(sql).fetchall() if r[0] and str(r[0]).strip()]

    depts = sorted(set(col("SELECT department FROM faculty UNION SELECT department FROM students")))
    names = col("SELECT name FROM faculty")
    subj = set(col("SELECT DISTINCT subject_name FROM marks_results"))
    subj |= set(col("SELECT DISTINCT subject_name FROM department_assignments"))
    for a in col("SELECT assigned_subjects FROM faculty"):
        subj |= {p.strip() for p in a.split(",") if p.strip()}
    events = col("SELECT event_name FROM app_events")
    titles = col("SELECT title FROM app_announcements") + events
    con.close()
    return {"dept": depts, "name": names, "subj": sorted(subj), "event": events, "title": titles,
            "day": DAYS, "per": PERIODS, "time": TIMES}


def generate(pools, per_template=30):
    rows = []
    for intent, temps in TEMPLATES.items():
        for t in temps:
            keys = [k for k in pools if "{" + k + "}" in t]
            if any(not pools[k] for k in keys):
                continue
            if not keys:
                rows.append((t, intent))
                continue
            for _ in range(per_template):
                vals = {k: random.choice(pools[k]) for k in keys}
                rows.append((t.format(**vals), intent))
    return rows


def read_csv_rows():
    if not CSV_FILE.exists():
        print("intents.csv illa, templates mattum use aagum")
        return []
    with open(CSV_FILE, encoding="utf-8-sig") as fh:
        return [(r["text"], r["intent"]) for r in csv.DictReader(fh) if r.get("text") and r.get("intent")]


def make_clf():
    features = make_union(
        TfidfVectorizer(analyzer="word", ngram_range=(1, 2)),
        TfidfVectorizer(analyzer="char_wb", ngram_range=(2, 5)),
    )
    return make_pipeline(features, LogisticRegression(max_iter=3000, C=10, class_weight="balanced"))


if __name__ == "__main__":
    rows = generate(build_pools()) + read_csv_rows()
    rows = [(norm(t), i) for t, i in rows if norm(t)]
    X = [t for t, _ in rows]
    y = [i for _, i in rows]
    print(f"Training rows: {len(X)}, intents: {len(set(y))}")

    Xtr, Xte, ytr, yte = train_test_split(X, y, test_size=0.2, random_state=42)
    check = make_clf()
    check.fit(Xtr, ytr)
    print(classification_report(yte, check.predict(Xte), zero_division=0))

    final = make_clf()
    final.fit(X, y)
    joblib.dump(final, MODEL_FILE)
    print("Model saved:", MODEL_FILE.name)