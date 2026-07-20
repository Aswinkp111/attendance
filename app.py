import io
import json
import os
import sqlite3
import sys
from collections import Counter, defaultdict
from datetime import date, datetime
from functools import wraps
from pathlib import Path

from flask import Flask, abort, flash, g, redirect, render_template, request, send_file, session, url_for
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from dotenv import load_dotenv
from psycopg import connect as pg_connect
from psycopg.rows import dict_row

load_dotenv()

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "replace-this-before-deploying")
DATABASE_URL = os.getenv("DATABASE_URL", "")
DATABASE = Path(os.getenv("DATABASE_PATH", "studenttrack.db"))
IMPORT_FILE = Path(os.getenv("IMPORT_EXCEL_PATH", r"C:\Users\user\Downloads\Students Course Details (1).xlsx"))


def is_postgres():
    return DATABASE_URL.startswith(("postgres://", "postgresql://"))


class DatabaseConnection:
    """Small compatibility layer so the same SQL works with SQLite and Supabase Postgres."""
    def __init__(self, connection, postgres=False):
        self.connection = connection
        self.postgres = postgres

    def execute(self, query, parameters=()):
        return self.connection.execute(query.replace("?", "%s") if self.postgres else query, parameters)

    def commit(self):
        self.connection.commit()

    def close(self):
        self.connection.close()


def db():
    if "db" not in g:
        if is_postgres():
            g.db = DatabaseConnection(pg_connect(DATABASE_URL, row_factory=dict_row), postgres=True)
        else:
            connection = sqlite3.connect(DATABASE)
            connection.row_factory = sqlite3.Row
            g.db = DatabaseConnection(connection)
    return g.db


def scalar(row):
    """Return the first column from either a SQLite or PostgreSQL result row."""
    return next(iter(row.values())) if isinstance(row, dict) else row[0]


@app.teardown_appcontext
def close_db(_error=None):
    connection = g.pop("db", None)
    if connection:
        connection.close()


def value(value):
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return value if value is not None else ""


def init_db():
    connection = pg_connect(DATABASE_URL, row_factory=dict_row) if is_postgres() else sqlite3.connect(DATABASE)
    schema = """
        CREATE TABLE IF NOT EXISTS students (
            id {id_type}, source_serial INTEGER UNIQUE, name TEXT NOT NULL,
            course TEXT, current_topic TEXT, progress TEXT, validity TEXT
        );
        CREATE TABLE IF NOT EXISTS staff_assignments (
            id {id_type}, staff TEXT NOT NULL, student_name TEXT NOT NULL,
            course TEXT, source_row INTEGER
        );
        CREATE TABLE IF NOT EXISTS attendance (
            id {id_type}, student_name TEXT NOT NULL, staff TEXT,
            attendance_date TEXT NOT NULL, status TEXT NOT NULL, updated_at TEXT NOT NULL,
            UNIQUE(student_name, attendance_date)
        );
        CREATE TABLE IF NOT EXISTS sheet_rows (
            id {id_type}, sheet_name TEXT NOT NULL, headers TEXT NOT NULL, row_data TEXT NOT NULL
        );
    """.format(id_type="BIGSERIAL PRIMARY KEY" if is_postgres() else "INTEGER PRIMARY KEY")
    if is_postgres():
        for statement in schema.split(";"):
            if statement.strip():
                connection.execute(statement)
    else:
        connection.executescript(schema)
    connection.commit()
    connection.close()


def run_migrations():
    with app.app_context():
        try:
            conn = db()
            id_type = "BIGSERIAL PRIMARY KEY" if is_postgres() else "INTEGER PRIMARY KEY"
            conn.execute(f"CREATE TABLE IF NOT EXISTS courses (id {id_type}, name TEXT UNIQUE)")
            # Backfill existing unique courses from students
            ignore_clause = "ON CONFLICT (name) DO NOTHING" if is_postgres() else "ON CONFLICT(name) DO NOTHING"
            # Actually sqlite supports ON CONFLICT DO NOTHING in newer versions, or we can use INSERT OR IGNORE
            insert_stmt = "INSERT INTO courses (name) SELECT DISTINCT course FROM students WHERE course IS NOT NULL AND course != '' "
            if is_postgres():
                insert_stmt += "ON CONFLICT DO NOTHING"
            else:
                insert_stmt = "INSERT OR IGNORE INTO courses (name) SELECT DISTINCT course FROM students WHERE course IS NOT NULL AND course != ''"
            conn.execute(insert_stmt)
            
            # Staff Table
            conn.execute(f"CREATE TABLE IF NOT EXISTS staff (id {id_type}, name TEXT UNIQUE, course TEXT)")
            staff_insert = "INSERT INTO staff (name, course) SELECT staff, MAX(course) FROM staff_assignments GROUP BY staff "
            if is_postgres():
                staff_insert += "ON CONFLICT DO NOTHING"
            else:
                staff_insert = "INSERT OR IGNORE INTO staff (name, course) SELECT staff, MAX(course) FROM staff_assignments GROUP BY staff"
            conn.execute(staff_insert)
            
            # Reviews Table
            conn.execute(f"CREATE TABLE IF NOT EXISTS reviews (id {id_type}, student_name TEXT NOT NULL, assigned_staff TEXT NOT NULL, status TEXT DEFAULT 'Pending', mark TEXT, notes TEXT, created_at TEXT)")
            
            conn.commit()
        except Exception as e:
            print("Migration failed:", e)

run_migrations()


def import_excel(source=IMPORT_FILE):
    """One-time/admin import. The web database becomes the live data store afterwards."""
    if hasattr(source, "read"):
        workbook = load_workbook(source, data_only=True)
    else:
        if not source.exists():
            raise FileNotFoundError(f"Excel import file not found: {source}")
        workbook = load_workbook(source, data_only=True)
    connection = db()
    for table in ("students", "staff_assignments", "attendance", "sheet_rows"):
        connection.execute(f"DELETE FROM {table}")

    for sheet in workbook.worksheets:
        rows = [[value(cell.value) for cell in row] for row in sheet.iter_rows()]
        if not rows:
            continue
        header_row = 1
        if sheet.title in {"July 30", "Aug 15", "Aug 31", "Nov 10", "Dec 31"}:
            header_row = 2
        headers = [str(item).strip() or f"Column {index + 1}" for index, item in enumerate(rows[header_row - 1])]
        for raw_row in rows[header_row:]:
            if any(item != "" for item in raw_row):
                connection.execute("INSERT INTO sheet_rows(sheet_name, headers, row_data) VALUES (?, ?, ?)",
                                   (sheet.title, json.dumps(headers), json.dumps(raw_row)))

    all_sheet = workbook["All"]
    for row in range(2, all_sheet.max_row + 1):
        serial, name, course, topic, progress, validity = [value(all_sheet.cell(row, col).value) for col in range(1, 7)]
        if name:
            connection.execute("INSERT INTO students(source_serial,name,course,current_topic,progress,validity) VALUES (?,?,?,?,?,?)",
                               (int(serial) if str(serial).isdigit() else None, name, course, topic, progress, validity))

    staff_sheet = workbook["Staff - Student"]
    active_staff = ""
    for row in range(2, staff_sheet.max_row + 1):
        staff = str(value(staff_sheet.cell(row, 2).value)).strip() or active_staff
        active_staff = staff
        student = str(value(staff_sheet.cell(row, 3).value)).strip()
        course = str(value(staff_sheet.cell(row, 4).value)).strip()
        if staff and student:
            connection.execute("INSERT INTO staff_assignments(staff,student_name,course,source_row) VALUES (?,?,?,?)",
                               (staff, student, course, row))
        for column in range(5, staff_sheet.max_column + 1):
            day = staff_sheet.cell(1, column).value
            status = str(value(staff_sheet.cell(row, column).value)).strip()
            status = {"P": "Present", "A": "Absent", "H": "Half Day"}.get(status, status)
            if student and isinstance(day, (datetime, date)) and status in {"Present", "Absent", "Half Day"}:
                connection.execute("INSERT INTO attendance(student_name,staff,attendance_date,status,updated_at) VALUES (?,?,?,?,?) ON CONFLICT (student_name, attendance_date) DO UPDATE SET staff=EXCLUDED.staff, status=EXCLUDED.status, updated_at=EXCLUDED.updated_at",
                                   (student, staff, day.date().isoformat() if isinstance(day, datetime) else day.isoformat(), status, datetime.now().isoformat(timespec="seconds")))
    connection.commit()


def require_role(*roles):
    def decorator(view):
        @wraps(view)
        def wrapped(*args, **kwargs):
            if session.get("role") not in roles:
                flash("Please sign in with the required role.", "error")
                return redirect(url_for("login"))
            return view(*args, **kwargs)
        return wrapped
    return decorator


@app.context_processor
def inject_globals():
    globals_dict = dict(nav_sheets=[], all_courses=[], all_staff=[])
    if session.get("role"):
        sheets = db().execute("SELECT sheet_name FROM sheet_rows WHERE sheet_name NOT IN ('July 30', 'Aug 15', 'Aug 31', 'Nov 10', 'Dec 31', 'All', 'Staff - Student') GROUP BY sheet_name ORDER BY sheet_name").fetchall()
        globals_dict["nav_sheets"] = [s["sheet_name"] for s in sheets]
        courses = db().execute("SELECT name FROM courses ORDER BY name").fetchall()
        globals_dict["all_courses"] = [c["name"] for c in courses]
        staff_members = db().execute("SELECT * FROM staff ORDER BY name").fetchall()
        globals_dict["all_staff"] = staff_members
    return globals_dict


def attendance_stats():
    latest = scalar(db().execute("SELECT MAX(attendance_date) FROM attendance").fetchone())
    all_time = Counter(row["status"] for row in db().execute("SELECT status FROM attendance"))
    latest_counts = Counter(row["status"] for row in db().execute("SELECT status FROM attendance WHERE attendance_date=?", (latest,))) if latest else Counter()
    return latest, all_time, latest_counts


@app.route("/")
def dashboard():
    students = db().execute("SELECT * FROM students ORDER BY name").fetchall()
    courses = Counter(row["course"] or "Not assigned" for row in students)
    latest, all_time, latest_counts = attendance_stats()
    
    # Exclude redundant sheets like 'All' and 'Staff - Student' since they are handled properly elsewhere
    sheets = db().execute("SELECT sheet_name, COUNT(*) AS count FROM sheet_rows WHERE sheet_name NOT IN ('July 30', 'Aug 15', 'Aug 31', 'Nov 10', 'Dec 31', 'All', 'Staff - Student') GROUP BY sheet_name ORDER BY sheet_name").fetchall()
    
    # Fetch latest attendance for each student so the UI can filter by it
    latest_attendance = {}
    if latest:
        for row in db().execute("SELECT student_name, status FROM attendance WHERE attendance_date=?", (latest,)).fetchall():
            latest_attendance[row["student_name"].lower()] = row["status"]
            
    # Add a pseudo column to students for frontend filtering
    for s in students:
        s["latest_status"] = ""
        # Match by exact or partial substring
        for att_name, att_status in latest_attendance.items():
            if att_name in s["name"].lower() or s["name"].lower() in att_name:
                s["latest_status"] = att_status
                break

    return render_template("dashboard.html", students=students, courses=courses, sheets=sheets,
                           latest=latest, all_time=all_time, latest_counts=latest_counts)


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        role = request.form.get("role")
        password = request.form.get("password", "")
        expected = os.getenv(f"{role.upper()}_PASSWORD", f"{role}123")
        if role in {"admin", "teacher"} and password == expected:
            session["role"] = role
            session["name"] = request.form.get("name", "").strip() or role.title()
            return redirect(url_for("dashboard"))
        flash("Incorrect role or password.", "error")
    return render_template("login.html")


@app.post("/logout")
def logout():
    session.clear()
    return redirect(url_for("dashboard"))


@app.route("/students/<int:student_id>", methods=["GET", "POST"])
@require_role("teacher", "admin")
def student(student_id):
    record = db().execute("SELECT * FROM students WHERE id=?", (student_id,)).fetchone()
    if not record:
        abort(404)
    if request.method == "POST":
        db().execute("UPDATE students SET current_topic=?, progress=?, validity=? WHERE id=?",
                     (request.form["current_topic"].strip(), request.form["progress"].strip(), request.form.get("validity", "").strip(), student_id))
        db().commit()
        flash("Student record updated.", "success")
        return redirect(url_for("student", student_id=student_id))
    
    # Fetch attendance (using substring match for cases like 'Abdul Sabith SB' vs 'Abdul Sabith')
    attendance = [row for row in db().execute("SELECT * FROM attendance ORDER BY attendance_date DESC")
                  if row["student_name"].lower() in record["name"].lower() or record["name"].lower() in row["student_name"].lower()]
    
    # Fetch presentation records
    presentation_rows = db().execute("SELECT headers, row_data FROM sheet_rows WHERE sheet_name='presentation'").fetchall()
    presentations = []
    if presentation_rows:
        raw_headers = json.loads(presentation_rows[0]["headers"])
        valid_indices = [i for i, h in enumerate(raw_headers) if not h.lower().startswith("column ")]
        headers = [raw_headers[i] for i in valid_indices]
        for r in presentation_rows:
            data = json.loads(r["row_data"])
            if any(record["name"].lower() in str(cell).lower() for cell in data):
                presentations.append(dict(zip(headers, [data[i] for i in valid_indices])))

    # Fetch review records
    review_rows = db().execute("SELECT headers, row_data FROM sheet_rows WHERE sheet_name='Students Review'").fetchall()
    reviews = []
    if review_rows:
        raw_headers = json.loads(review_rows[0]["headers"])
        valid_indices = [i for i, h in enumerate(raw_headers) if not h.lower().startswith("column ")]
        headers = [raw_headers[i] for i in valid_indices]
        for r in review_rows:
            data = json.loads(r["row_data"])
            if any(record["name"].lower() in str(cell).lower() for cell in data):
                reviews.append(dict(zip(headers, [data[i] for i in valid_indices])))

    attendance_counts = {"Present": 0, "Absent": 0, "Half Day": 0}
    for a in attendance:
        if a["status"] in attendance_counts:
            attendance_counts[a["status"]] += 1

    formal_reviews = db().execute("SELECT * FROM reviews WHERE student_name=? ORDER BY id DESC", (record["name"],)).fetchall()

    return render_template("student.html", student=record, attendance=attendance, presentations=presentations, reviews=reviews, formal_reviews=formal_reviews, attendance_counts=attendance_counts)


@app.route("/admin/students", methods=["GET", "POST"])
@require_role("admin")
def add_student():
    if request.method == "POST":
        serial = scalar(db().execute("SELECT COALESCE(MAX(source_serial),0)+1 FROM students").fetchone())
        db().execute("INSERT INTO students(source_serial,name,course,current_topic,progress,validity) VALUES (?,?,?,?,?,?)",
                     (serial, request.form["name"].strip(), request.form["course"].strip(), request.form["topic"].strip(),
                      request.form["progress"].strip(), request.form["validity"]))
        db().commit()
        flash("New student added to StudentTrack.", "success")
        return redirect(url_for("dashboard"))
    return render_template("add_student.html")

@app.route("/admin/courses", methods=["GET", "POST"])
@require_role("admin")
def manage_courses():
    if request.method == "POST":
        course_name = request.form.get("name", "").strip()
        if course_name:
            try:
                db().execute("INSERT INTO courses(name) VALUES (?)", (course_name,))
                db().commit()
                flash("Course added.", "success")
            except Exception:
                flash("Course already exists.", "error")
        return redirect(url_for("manage_courses"))
        
    courses = db().execute("SELECT * FROM courses ORDER BY name").fetchall()
    return render_template("courses.html", courses=courses)


@app.post("/admin/courses/delete/<int:course_id>")
@require_role("admin")
def delete_course(course_id):
    db().execute("DELETE FROM courses WHERE id=?", (course_id,))
    db().commit()
    flash("Course removed.", "success")
    return redirect(url_for("manage_courses"))

@app.route("/admin/reviews/assign", methods=["GET", "POST"])
@require_role("admin")
def assign_review():
    if request.method == "POST":
        student = request.form.get("student_name").strip()
        staff = request.form.get("staff_name").strip()
        created_at = datetime.now().isoformat(timespec="seconds")
        db().execute("INSERT INTO reviews(student_name, assigned_staff, status, created_at) VALUES (?,?,?,?)", 
                     (student, staff, "Pending", created_at))
        db().commit()
        flash(f"Review declared for {student} with {staff}.", "success")
        return redirect(url_for("assign_review"))
    
    students = db().execute("SELECT name FROM students ORDER BY name").fetchall()
    staff_members = db().execute("SELECT name FROM staff ORDER BY name").fetchall()
    reviews = db().execute("SELECT * FROM reviews ORDER BY id DESC").fetchall()
    return render_template("assign_review.html", students=students, staff_members=staff_members, reviews=reviews)

@app.post("/admin/reviews/delete/<int:review_id>")
@require_role("admin")
def delete_review(review_id):
    db().execute("DELETE FROM reviews WHERE id=?", (review_id,))
    db().commit()
    flash("Review assignment removed.", "success")
    return redirect(url_for("assign_review"))

@app.route("/reviews/my-reviews", methods=["GET", "POST"])
@require_role("teacher", "admin")
def my_reviews():
    staff_name = session.get("name")
    if request.method == "POST":
        review_id = request.form.get("review_id")
        mark = request.form.get("mark", "").strip()
        notes = request.form.get("notes", "").strip()
        db().execute("UPDATE reviews SET mark=?, notes=?, status='Completed' WHERE id=? AND assigned_staff=?", 
                     (mark, notes, review_id, staff_name))
        db().commit()
        flash("Mark submitted.", "success")
        return redirect(url_for("my_reviews"))
        
    reviews = db().execute("SELECT * FROM reviews WHERE assigned_staff=? ORDER BY id DESC", (staff_name,)).fetchall()
    return render_template("my_reviews.html", reviews=reviews)

@app.route("/admin/staff", methods=["GET", "POST"])
@require_role("admin")
def manage_staff():
    if request.method == "POST":
        action = request.form.get("action")
        if action == "add_staff":
            staff_name = request.form.get("name", "").strip()
            staff_course = ", ".join(request.form.getlist("course"))
            if staff_name:
                try:
                    db().execute("INSERT INTO staff(name, course) VALUES (?,?)", (staff_name, staff_course))
                    db().commit()
                    flash("Staff member created.", "success")
                except Exception:
                    flash("Staff member already exists.", "error")
        elif action == "add_assignment":
            db().execute("INSERT INTO staff_assignments(staff,student_name,course,source_row) VALUES (?,?,?,?)",
                         (request.form["staff"].strip(), request.form["student_name"].strip(), request.form["course"].strip(), None))
            db().commit()
            flash("Staff assignment added.", "success")
        return redirect(url_for("manage_staff"))
        
    assignments = db().execute("SELECT * FROM staff_assignments ORDER BY staff, student_name").fetchall()
    students = db().execute("SELECT name FROM students ORDER BY name").fetchall()
    staff_members = db().execute("SELECT * FROM staff ORDER BY name").fetchall()
    return render_template("staff.html", assignments=assignments, students=students, staff_members=staff_members)

@app.post("/admin/staff/delete_member/<int:staff_id>")
@require_role("admin")
def delete_staff_member(staff_id):
    db().execute("DELETE FROM staff WHERE id=?", (staff_id,))
    db().commit()
    flash("Staff member removed.", "success")
    return redirect(url_for("manage_staff"))


@app.post("/admin/staff/edit_member/<int:staff_id>")
@require_role("admin")
def edit_staff_member(staff_id):
    name = request.form.get("name", "").strip()
    courses = ", ".join(request.form.getlist("course"))
    db().execute("UPDATE staff SET name=?, course=? WHERE id=?", (name, courses, staff_id))
    db().commit()
    flash("Staff member updated.", "success")
    return redirect(url_for("manage_staff"))


@app.post("/admin/staff/edit/<int:assignment_id>")
@require_role("admin")
def edit_staff_assignment(assignment_id):
    db().execute("UPDATE staff_assignments SET staff=?, course=? WHERE id=?",
                 (request.form["staff"].strip(), request.form["course"].strip(), assignment_id))
    db().commit()
    flash("Staff assignment updated.", "success")
    return redirect(url_for("manage_staff"))


@app.post("/admin/staff/delete/<int:assignment_id>")
@require_role("admin")
def delete_staff_assignment(assignment_id):
    db().execute("DELETE FROM staff_assignments WHERE id=?", (assignment_id,))
    db().commit()
    flash("Staff assignment removed.", "success")
    return redirect(url_for("manage_staff"))
@app.route("/attendance", methods=["GET", "POST"])
@require_role("teacher", "admin")
def attendance():
    groups = defaultdict(list)
    for row in db().execute("SELECT * FROM staff_assignments ORDER BY staff, student_name"):
        groups[row["staff"]].append(row)
    staff_names = list(groups)
    selected_staff = request.values.get("staff") or (session.get("name") if session.get("name") in groups else (staff_names[0] if staff_names else ""))
    if request.method == "POST":
        day = request.form["date"]
        for assignment in groups.get(selected_staff, []):
            status = request.form.get(f"status_{assignment['id']}")
            if status in {"Present", "Absent", "Half Day"}:
                db().execute("INSERT INTO attendance(student_name,staff,attendance_date,status,updated_at) VALUES (?,?,?,?,?) "
                             "ON CONFLICT(student_name,attendance_date) DO UPDATE SET staff=excluded.staff,status=excluded.status,updated_at=excluded.updated_at",
                             (assignment["student_name"], selected_staff, day, status, datetime.now().isoformat(timespec="seconds")))
        db().commit()
        flash("Attendance saved.", "success")
        return redirect(url_for("attendance", staff=selected_staff))
    return render_template("attendance.html", groups=groups, selected_staff=selected_staff, today=date.today().isoformat())


@app.route("/data/<sheet_name>")
@require_role("teacher", "admin")
def sheet_data(sheet_name):
    rows = db().execute("SELECT id,headers,row_data FROM sheet_rows WHERE sheet_name=?", (sheet_name,)).fetchall()
    if not rows:
        abort(404)
        
    raw_headers = json.loads(rows[0]["headers"])
    valid_indices = [i for i, h in enumerate(raw_headers) if not h.lower().startswith("column ")]
    headers = [raw_headers[i] for i in valid_indices]
    
    prepared_rows = []
    for row in rows:
        data = json.loads(row["row_data"])
        # Extract only valid columns and strip times from dates (e.g., '2026-07-17T00:00:00' -> '2026-07-17')
        filtered_values = []
        for i in valid_indices:
            val = str(data[i]) if data[i] is not None else ""
            if "T00:00:00" in val or ("T" in val and val.endswith("00")):
                val = val.split("T")[0]
            filtered_values.append(val)
        prepared_rows.append({"id": row["id"], "values": filtered_values})
        
    return render_template("sheet_data.html", sheet_name=sheet_name, headers=headers, rows=prepared_rows)


@app.route("/data/<sheet_name>/rows/<int:row_id>", methods=["GET", "POST"])
@require_role("teacher", "admin")
def edit_sheet_row(sheet_name, row_id):
    record = db().execute("SELECT * FROM sheet_rows WHERE id=? AND sheet_name=?", (row_id, sheet_name)).fetchone()
    if not record:
        abort(404)
    headers = json.loads(record["headers"])
    if request.method == "POST":
        row_data = [request.form.get(f"field_{index}", "").strip() for index in range(len(headers))]
        db().execute("UPDATE sheet_rows SET row_data=? WHERE id=?", (json.dumps(row_data), row_id))
        db().commit()
        flash(f"{sheet_name} record updated.", "success")
        return redirect(url_for("sheet_data", sheet_name=sheet_name))
    return render_template("sheet_form.html", sheet_name=sheet_name, headers=headers,
                           values=json.loads(record["row_data"]), action="Edit record")


@app.route("/data/<sheet_name>/add", methods=["GET", "POST"])
@require_role("admin")
def add_sheet_row(sheet_name):
    first_row = db().execute("SELECT headers FROM sheet_rows WHERE sheet_name=? LIMIT 1", (sheet_name,)).fetchone()
    if not first_row:
        abort(404)
    headers = json.loads(first_row["headers"])
    if request.method == "POST":
        row_data = [request.form.get(f"field_{index}", "").strip() for index in range(len(headers))]
        db().execute("INSERT INTO sheet_rows(sheet_name,headers,row_data) VALUES (?,?,?)",
                     (sheet_name, json.dumps(headers), json.dumps(row_data)))
        db().commit()
        flash(f"New {sheet_name} record added.", "success")
        return redirect(url_for("sheet_data", sheet_name=sheet_name))
    return render_template("sheet_form.html", sheet_name=sheet_name, headers=headers,
                           values=[""] * len(headers), action="Add record")


@app.route("/admin/report")
@require_role("admin")
def master_report():
    total_students = scalar(db().execute("SELECT COUNT(*) FROM students").fetchone())
    total_staff = scalar(db().execute("SELECT COUNT(*) FROM staff").fetchone())
    total_courses = scalar(db().execute("SELECT COUNT(*) FROM courses").fetchone())
    total_reviews = scalar(db().execute("SELECT COUNT(*) FROM reviews").fetchone())
    pending_reviews = scalar(db().execute("SELECT COUNT(*) FROM reviews WHERE status='Pending'").fetchone())
    completed_reviews = scalar(db().execute("SELECT COUNT(*) FROM reviews WHERE status='Completed'").fetchone())
    
    all_attendance = db().execute("SELECT * FROM attendance ORDER BY attendance_date DESC, student_name").fetchall()
    staff_breakdown = db().execute("SELECT staff, COUNT(*) as count FROM staff_assignments GROUP BY staff ORDER BY count DESC").fetchall()
    
    # Fetch all presentations
    presentation_rows = db().execute("SELECT headers, row_data FROM sheet_rows WHERE sheet_name='presentation'").fetchall()
    presentations = []
    if presentation_rows:
        raw_headers = json.loads(presentation_rows[0]["headers"])
        valid_indices = [i for i, h in enumerate(raw_headers) if not h.lower().startswith("column ")]
        p_headers = [raw_headers[i] for i in valid_indices]
        for r in presentation_rows:
            data = json.loads(r["row_data"])
            presentations.append(dict(zip(p_headers, [data[i] for i in valid_indices])))
            
    # Fetch all new formal reviews
    all_reviews = db().execute("SELECT * FROM reviews ORDER BY id DESC").fetchall()
    
    # Fetch all old reviews
    old_review_rows = db().execute("SELECT headers, row_data FROM sheet_rows WHERE sheet_name='Students Review'").fetchall()
    old_reviews = []
    if old_review_rows:
        raw_headers = json.loads(old_review_rows[0]["headers"])
        valid_indices = [i for i, h in enumerate(raw_headers) if not h.lower().startswith("column ")]
        or_headers = [raw_headers[i] for i in valid_indices]
        for r in old_review_rows:
            data = json.loads(r["row_data"])
            old_reviews.append(dict(zip(or_headers, [data[i] for i in valid_indices])))
    
    return render_template("master_report.html",
                           total_students=total_students,
                           total_staff=total_staff,
                           total_courses=total_courses,
                           total_reviews=total_reviews,
                           pending_reviews=pending_reviews,
                           completed_reviews=completed_reviews,
                           all_attendance=all_attendance,
                           presentations=presentations,
                           all_reviews=all_reviews,
                           old_reviews=old_reviews,
                           staff_breakdown=staff_breakdown)


@app.get("/reports/download")
@require_role("admin")
def download_report():
    book = Workbook()
    book.remove(book.active)
    used_table_names = set()
    
    # 1. Dashboard Overview
    dash = book.create_sheet("Dashboard Overview")
    dash.append(["StudentTrack Master Report"])
    dash["A1"].font = dash["A1"].font.copy(bold=True, size=16)
    dash.append([])
    dash.append(["Report Generated", datetime.now().strftime("%Y-%m-%d %H:%M")])
    dash.append(["Total Students", scalar(db().execute("SELECT COUNT(*) FROM students").fetchone())])
    dash.append(["Total Staff", scalar(db().execute("SELECT COUNT(*) FROM staff").fetchone())])
    dash.append(["Total Courses", scalar(db().execute("SELECT COUNT(*) FROM courses").fetchone())])
    
    latest_att = scalar(db().execute("SELECT MAX(attendance_date) FROM attendance").fetchone())
    dash.append(["Latest Attendance Date", latest_att or "None"])
    
    for row in dash.iter_rows(min_row=3, max_row=7, min_col=1, max_col=1):
        for cell in row:
            cell.font = cell.font.copy(bold=True)
    
    dash.column_dimensions["A"].width = 25
    dash.column_dimensions["B"].width = 20

    # Tables to export
    tables = [
        ("Students", ["ID", "Name", "Course", "Current Topic", "Progress", "Validity"], "SELECT source_serial,name,course,current_topic,progress,validity FROM students ORDER BY name"),
        ("Attendance", ["Date", "Staff", "Student", "Status", "Updated At"], "SELECT attendance_date,staff,student_name,status,updated_at FROM attendance ORDER BY attendance_date DESC,student_name"),
        ("Staff Members", ["ID", "Name", "Courses Taught"], "SELECT id, name, course FROM staff ORDER BY name"),
        ("Attendance Groups", ["Staff", "Student", "Course"], "SELECT staff, student_name, course FROM staff_assignments ORDER BY staff, student_name"),
        ("Formal Reviews", ["ID", "Student", "Staff", "Status", "Mark", "Notes", "Date"], "SELECT id, student_name, assigned_staff, status, mark, notes, created_at FROM reviews ORDER BY id DESC")
    ]
    
    for title, columns, query in tables:
        sheet = book.create_sheet(title)
        sheet.append(columns)
        for row in db().execute(query):
            sheet.append(list(row.values()) if isinstance(row, dict) else list(row))
        
        if sheet.max_row > 1:
            safe_name = title.replace(" ", "_")
            if not safe_name[0].isalpha(): safe_name = "T_" + safe_name
            while safe_name in used_table_names: safe_name += "_1"
            used_table_names.add(safe_name)
            tab = Table(displayName=safe_name, ref=f"A1:{sheet.cell(row=sheet.max_row, column=len(columns)).coordinate}")
            style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
            tab.tableStyleInfo = style
            sheet.add_table(tab)
            for i, _ in enumerate(columns, 1):
                sheet.column_dimensions[sheet.cell(row=1, column=i).column_letter].width = 18

    # Include every original workbook sheet
    for source in db().execute("SELECT DISTINCT sheet_name FROM sheet_rows ORDER BY sheet_name"):
        title = source["sheet_name"][:31]
        if title in book.sheetnames:
            title = f"{title[:27]} data"
        source_rows = db().execute("SELECT headers,row_data FROM sheet_rows WHERE sheet_name=?", (source["sheet_name"],)).fetchall()
        if not source_rows:
            continue
        sheet = book.create_sheet(title)
        headers = json.loads(source_rows[0]["headers"])
        sheet.append(headers)
        for source_row in source_rows:
            sheet.append(json.loads(source_row["row_data"]))
            
        if sheet.max_row > 1:
            safe_name = "".join(c if c.isalnum() else "_" for c in title)
            if not safe_name[0].isalpha(): safe_name = "T_" + safe_name
            while safe_name in used_table_names: safe_name += "_1"
            used_table_names.add(safe_name)
            tab = Table(displayName=safe_name, ref=f"A1:{sheet.cell(row=sheet.max_row, column=len(headers)).coordinate}")
            style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
            tab.tableStyleInfo = style
            sheet.add_table(tab)
            for i, _ in enumerate(headers, 1):
                sheet.column_dimensions[sheet.cell(row=1, column=i).column_letter].width = 15

    stream = io.BytesIO()
    book.save(stream)
    stream.seek(0)
    return send_file(stream, as_attachment=True, download_name=f"StudentTrack-Master-Report-{date.today().isoformat()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


init_db()


if __name__ == "__main__":
    with app.app_context():
        if scalar(db().execute("SELECT COUNT(*) FROM students").fetchone()) == 0 and IMPORT_FILE.exists():
            import_excel()
    app.run(debug=True)
