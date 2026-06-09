from flask import Flask, render_template, request, redirect, session, send_file, jsonify
from werkzeug.utils import secure_filename
from datetime import datetime
import sqlite3
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import os

app = Flask(__name__)
app.secret_key = "grading_system_secret_key"
# ── Paths (works locally and on Render/cloud) ──
BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
DB_PATH    = os.path.join(BASE_DIR, "database", "grading.db")
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(os.path.join(BASE_DIR, "database"), exist_ok=True)
app.config["UPLOAD_FOLDER"] = UPLOAD_DIR

# ─────────────────────────────────────────
# TRANSMUTATION TABLE (DepEd)
# ─────────────────────────────────────────
TRANSMUTATION = [
    (100,100,100),(98.40,99.99,99),(96.80,98.39,98),(95.20,96.79,97),(93.60,95.19,96),
    (92.00,93.59,95),(90.40,91.99,94),(88.80,90.39,93),(87.20,88.79,92),(85.60,87.19,91),
    (84.00,85.59,90),(82.40,83.99,89),(80.80,82.39,88),(79.20,80.79,87),(77.60,79.19,86),
    (76.00,77.59,85),(74.40,75.99,84),(72.80,74.39,83),(71.20,72.79,82),(69.60,71.19,81),
    (68.00,69.59,80),(66.40,67.99,79),(64.80,66.39,78),(63.20,64.79,77),(61.60,63.19,76),
    (60.00,61.59,75),(56.00,59.99,74),(52.00,55.99,73),(48.00,51.99,72),(44.00,47.99,71),
    (40.00,43.99,70),(36.00,39.99,69),(32.00,35.99,68),(28.00,31.99,67),(24.00,27.99,66),
    (20.00,23.99,65),(16.00,19.99,64),(12.00,15.99,63),(8.00,11.99,62),(4.00,7.99,61),
    (0,3.99,60)
]

def transmute(initial):
    if initial is None: return None
    try:
        val = float(initial)
    except: return None
    if val == 100: return 100
    for low, high, grade in TRANSMUTATION:
        if low <= val <= high:
            return grade
    return 60

# ─────────────────────────────────────────
# DB INIT
# ─────────────────────────────────────────
def init_db():
    conn = sqlite3.connect(DB_PATH)
    cur  = conn.cursor()
    cur.execute("""CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT NOT NULL UNIQUE, password TEXT NOT NULL)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS classes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        class_name TEXT NOT NULL, school_year TEXT NOT NULL)""")
    cur.execute("""CREATE TABLE IF NOT EXISTS students (
        id INTEGER PRIMARY KEY AUTOINCREMENT, student_no TEXT,
        lastname TEXT NOT NULL, firstname TEXT NOT NULL,
        gender TEXT NOT NULL DEFAULT 'Male',
        class_id INTEGER,
        FOREIGN KEY (class_id) REFERENCES classes(id))""")
    # Migrate existing DB — add gender if missing
    try:
        cur.execute("ALTER TABLE students ADD COLUMN gender TEXT NOT NULL DEFAULT 'Male'")
        conn.commit()
    except: pass
    # Attendance now has session (AM/PM)
    cur.execute("""CREATE TABLE IF NOT EXISTS attendance (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        attendance_date TEXT NOT NULL, attendance_time TEXT,
        session TEXT NOT NULL DEFAULT 'AM',
        student_id INTEGER NOT NULL, class_id INTEGER NOT NULL,
        status TEXT NOT NULL DEFAULT 'Present', remarks TEXT,
        FOREIGN KEY (student_id) REFERENCES students(id),
        FOREIGN KEY (class_id) REFERENCES classes(id))""")
    # Add session column to existing attendance if missing
    try:
        cur.execute("ALTER TABLE attendance ADD COLUMN session TEXT NOT NULL DEFAULT 'AM'")
        conn.commit()
    except: pass
    cur.execute("""CREATE TABLE IF NOT EXISTS subjects (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        subject_name TEXT NOT NULL UNIQUE)""")
    # grade_settings: percentage config per class+subject+period
    cur.execute("""CREATE TABLE IF NOT EXISTS grade_settings (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        class_id INTEGER NOT NULL, subject TEXT NOT NULL, period TEXT NOT NULL,
        ww_pct REAL NOT NULL DEFAULT 30,
        pt_pct REAL NOT NULL DEFAULT 50,
        exam_pct REAL NOT NULL DEFAULT 20,
        UNIQUE(class_id, subject, period))""")
    # quizzes table
    cur.execute("""CREATE TABLE IF NOT EXISTS quiz_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        class_id INTEGER NOT NULL, subject TEXT NOT NULL, period TEXT NOT NULL,
        category TEXT NOT NULL,
        item_no INTEGER NOT NULL,
        title TEXT,
        total_items INTEGER NOT NULL DEFAULT 10,
        UNIQUE(class_id, subject, period, category, item_no))""")
    # quiz scores per student
    cur.execute("""CREATE TABLE IF NOT EXISTS quiz_scores (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        quiz_item_id INTEGER NOT NULL,
        student_id INTEGER NOT NULL,
        score REAL,
        UNIQUE(quiz_item_id, student_id),
        FOREIGN KEY (quiz_item_id) REFERENCES quiz_items(id),
        FOREIGN KEY (student_id) REFERENCES students(id))""")
    # computed grades (from class record)
    cur.execute("""CREATE TABLE IF NOT EXISTS grades (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        student_id INTEGER NOT NULL, class_id INTEGER NOT NULL,
        subject TEXT NOT NULL, period TEXT NOT NULL,
        ww_total REAL, pt_total REAL, exam_total REAL,
        initial_grade REAL, transmuted_grade REAL,
        FOREIGN KEY (student_id) REFERENCES students(id),
        FOREIGN KEY (class_id) REFERENCES classes(id))""")
    conn.commit()
    cur.execute("SELECT id FROM users WHERE username='admin'")
    if cur.fetchone() is None:
        cur.execute("INSERT INTO users (username,password) VALUES (?,?)", ("admin","admin123"))
        conn.commit()
    for s in ["Filipino","English","Mathematics","Science",
              "Araling Panlipunan","MAPEH","TLE","Values Education"]:
        cur.execute("INSERT OR IGNORE INTO subjects (subject_name) VALUES (?)", (s,))
    conn.commit()
    conn.close()

init_db()

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def login_required(f):
    from functools import wraps
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user_id" not in session:
            return redirect("/")
        return f(*args, **kwargs)
    return decorated

def excel_header(ws, headers, hf, hfont, bdr):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill = hf; cell.font = hfont; cell.border = bdr
        cell.alignment = Alignment(horizontal="center")

def make_border():
    thin = Side(style="thin", color="CCCCCC")
    return Border(left=thin, right=thin, top=thin, bottom=thin)

# ─────────────────────────────────────────
# CLASS RECORD GRADE COMPUTATION
# ─────────────────────────────────────────
def compute_student_grade(conn, student_id, class_id, subject, period):
    """
    For each category (WW, PT, Exam):
      category_score = sum(scores) / sum(total_items) * 100 * pct/100
    initial_grade = WW_score + PT_score + Exam_score
    transmuted = transmute(initial_grade)
    """
    settings = conn.execute(
        "SELECT ww_pct, pt_pct, exam_pct FROM grade_settings WHERE class_id=? AND subject=? AND period=?",
        (class_id, subject, period)
    ).fetchone()
    ww_pct   = settings["ww_pct"]   if settings else 30.0
    pt_pct   = settings["pt_pct"]   if settings else 50.0
    exam_pct = settings["exam_pct"] if settings else 20.0

    cat_scores = {}
    for cat, pct in [("WW", ww_pct), ("PT", pt_pct), ("Exam", exam_pct)]:
        items = conn.execute("""
            SELECT qi.id, qi.total_items, qs.score
            FROM quiz_items qi
            LEFT JOIN quiz_scores qs ON qi.id = qs.quiz_item_id AND qs.student_id=?
            WHERE qi.class_id=? AND qi.subject=? AND qi.period=? AND qi.category=?
            ORDER BY qi.item_no
        """, (student_id, class_id, subject, period, cat)).fetchall()
        if not items:
            cat_scores[cat] = None
            continue
        total_items  = sum(i["total_items"] for i in items)
        total_scores = sum(i["score"] for i in items if i["score"] is not None)
        scored_items = [i for i in items if i["score"] is not None]
        if not scored_items:
            cat_scores[cat] = None
            continue
        # Use only items that have been scored
        scored_total = sum(i["total_items"] for i in scored_items)
        cat_scores[cat] = round((total_scores / scored_total) * 100 * (pct / 100), 4)

    ww   = cat_scores.get("WW")
    pt   = cat_scores.get("PT")
    exam = cat_scores.get("Exam")

    if all(v is not None for v in [ww, pt, exam]):
        initial = round(ww + pt + exam, 2)
    else:
        vals = [v for v in [ww, pt, exam] if v is not None]
        initial = round(sum(vals), 2) if vals else None

    transmuted = transmute(initial) if initial is not None else None
    return ww, pt, exam, initial, transmuted

def recompute_all_grades(conn, class_id, subject, period):
    """Recompute and save grades for all students in a class."""
    students = conn.execute(
        "SELECT id FROM students WHERE class_id=?", (class_id,)
    ).fetchall()
    for s in students:
        sid = s["id"]
        ww, pt, exam, initial, transmuted = compute_student_grade(
            conn, sid, class_id, subject, period)
        ex = conn.execute(
            "SELECT id FROM grades WHERE student_id=? AND class_id=? AND subject=? AND period=?",
            (sid, class_id, subject, period)
        ).fetchone()
        if ex:
            conn.execute("""UPDATE grades SET ww_total=?,pt_total=?,exam_total=?,
                initial_grade=?,transmuted_grade=? WHERE id=?""",
                (ww, pt, exam, initial, transmuted, ex["id"]))
        else:
            conn.execute("""INSERT INTO grades
                (student_id,class_id,subject,period,ww_total,pt_total,exam_total,initial_grade,transmuted_grade)
                VALUES (?,?,?,?,?,?,?,?,?)""",
                (sid, class_id, subject, period, ww, pt, exam, initial, transmuted))
    conn.commit()

# ─────────────────────────────────────────
# LOGIN / LOGOUT
# ─────────────────────────────────────────
@app.route("/", methods=["GET", "POST"])
def login():
    error = None
    if request.method == "POST":
        username = request.form["username"]
        password = request.form["password"]
        conn = get_db()
        user = conn.execute("SELECT * FROM users WHERE username=? AND password=?",
                            (username, password)).fetchone()
        conn.close()
        if user:
            session["user_id"]  = user["id"]
            session["username"] = user["username"]
            return redirect("/dashboard")
        error = "Invalid username or password."
    return render_template("login.html", error=error)

@app.route("/logout")
def logout():
    session.clear()
    return redirect("/")

# ─────────────────────────────────────────
# DASHBOARD
# ─────────────────────────────────────────
@app.route("/dashboard")
@login_required
def dashboard():
    conn = get_db()
    total_students   = conn.execute("SELECT COUNT(*) FROM students").fetchone()[0]
    total_classes    = conn.execute("SELECT COUNT(*) FROM classes").fetchone()[0]
    total_attendance = conn.execute("SELECT COUNT(*) FROM attendance").fetchone()[0]
    total_grades     = conn.execute("SELECT COUNT(*) FROM grades").fetchone()[0]
    recent_attendance = conn.execute("""
        SELECT a.attendance_date, s.lastname, s.firstname, a.status, a.session
        FROM attendance a JOIN students s ON a.student_id=s.id
        ORDER BY a.id DESC LIMIT 8""").fetchall()
    conn.close()
    return render_template("dashboard.html",
        username=session["username"],
        total_students=total_students, total_classes=total_classes,
        total_attendance=total_attendance, total_grades=total_grades,
        recent_attendance=recent_attendance)

# ─────────────────────────────────────────
# CLASSES
# ─────────────────────────────────────────
@app.route("/classes", methods=["GET", "POST"])
@login_required
def classes():
    conn = get_db(); msg = msg_type = None
    if request.method == "POST":
        class_name  = request.form["class_name"].strip()
        school_year = request.form["school_year"].strip()
        if conn.execute("SELECT id FROM classes WHERE class_name=? AND school_year=?",
                        (class_name, school_year)).fetchone():
            msg = f"Class '{class_name}' for {school_year} already exists."; msg_type = "warning"
        else:
            conn.execute("INSERT INTO classes (class_name,school_year) VALUES (?,?)",
                         (class_name, school_year))
            conn.commit(); msg = f"Class '{class_name}' added."; msg_type = "success"
    classes = conn.execute("""SELECT c.id,c.class_name,c.school_year,COUNT(s.id) as cnt
        FROM classes c LEFT JOIN students s ON s.class_id=c.id
        GROUP BY c.id ORDER BY c.class_name""").fetchall()
    conn.close()
    return render_template("classes.html", classes=classes, msg=msg, msg_type=msg_type)

@app.route("/edit_class/<int:class_id>", methods=["GET", "POST"])
@login_required
def edit_class(class_id):
    conn = get_db()
    if request.method == "POST":
        conn.execute("UPDATE classes SET class_name=?,school_year=? WHERE id=?",
                     (request.form["class_name"], request.form["school_year"], class_id))
        conn.commit(); conn.close(); return redirect("/classes")
    class_item = conn.execute("SELECT * FROM classes WHERE id=?", (class_id,)).fetchone()
    conn.close()
    return render_template("edit_class.html", class_item=class_item)

@app.route("/delete_class/<int:class_id>")
@login_required
def delete_class(class_id):
    conn = get_db()
    count = conn.execute("SELECT COUNT(*) FROM students WHERE class_id=?", (class_id,)).fetchone()[0]
    if count > 0:
        conn.close()
        return render_template("error.html",
            message=f"Cannot delete — {count} student(s) are still in this class.", back_url="/classes")
    conn.execute("DELETE FROM classes WHERE id=?", (class_id,))
    conn.commit(); conn.close(); return redirect("/classes")

# ─────────────────────────────────────────
# STUDENTS
# ─────────────────────────────────────────
@app.route("/students", methods=["GET", "POST"])
@login_required
def students():
    conn = get_db(); msg = msg_type = None
    if request.method == "POST":
        lastname  = request.form["lastname"].strip()
        firstname = request.form["firstname"].strip()
        gender    = request.form.get("gender","Male")
        class_id  = request.form["class_id"]
        if conn.execute("SELECT id FROM students WHERE lastname=? AND firstname=? AND class_id=?",
                        (lastname, firstname, class_id)).fetchone():
            msg = f"'{lastname}, {firstname}' already exists."; msg_type = "warning"
        else:
            conn.execute("INSERT INTO students (lastname,firstname,gender,class_id) VALUES (?,?,?,?)",
                         (lastname, firstname, gender, class_id))
            conn.commit(); msg = f"Student '{lastname}, {firstname}' added."; msg_type = "success"
    sort_by = request.args.get("sort","lastname")
    sort_sql = "s.gender, s.lastname, s.firstname" if sort_by=="gender" else "s.lastname,s.firstname"
    students = conn.execute(f"""SELECT s.id,s.lastname,s.firstname,s.gender,c.class_name
        FROM students s LEFT JOIN classes c ON s.class_id=c.id
        ORDER BY {sort_sql}""").fetchall()
    classes = conn.execute("SELECT id,class_name FROM classes ORDER BY class_name").fetchall()
    conn.close()
    return render_template("students.html", students=students, classes=classes, msg=msg, msg_type=msg_type)

@app.route("/edit_student/<int:student_id>", methods=["GET", "POST"])
@login_required
def edit_student(student_id):
    conn = get_db()
    if request.method == "POST":
        conn.execute("UPDATE students SET lastname=?,firstname=?,gender=?,class_id=? WHERE id=?",
                     (request.form["lastname"], request.form["firstname"],
                      request.form.get("gender","Male"),
                      request.form["class_id"], student_id))
        conn.commit(); conn.close(); return redirect("/students")
    student = conn.execute(
        "SELECT id,student_no,lastname,firstname,gender,class_id FROM students WHERE id=?",
        (student_id,)).fetchone()
    classes = conn.execute("SELECT id,class_name FROM classes ORDER BY class_name").fetchall()
    conn.close()
    return render_template("edit_student.html", student=student, classes=classes)

@app.route("/delete_student/<int:student_id>")
@login_required
def delete_student(student_id):
    conn = get_db()
    for tbl in ["students","attendance","grades","quiz_scores"]:
        if tbl == "quiz_scores":
            conn.execute("DELETE FROM quiz_scores WHERE student_id=?", (student_id,))
        elif tbl == "students":
            conn.execute("DELETE FROM students WHERE id=?", (student_id,))
        else:
            conn.execute(f"DELETE FROM {tbl} WHERE student_id=?", (student_id,))
    conn.commit(); conn.close(); return redirect("/students")

@app.route("/export_students")
@login_required
def export_students():
    conn = get_db()
    rows = conn.execute("""SELECT s.lastname,s.firstname,s.gender,c.class_name
        FROM students s LEFT JOIN classes c ON s.class_id=c.id
        ORDER BY s.lastname""").fetchall()
    conn.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Students"
    hf = PatternFill("solid",fgColor="1A5276"); hfont = Font(bold=True,color="FFFFFF"); bdr = make_border()
    excel_header(ws, ["Last Name","First Name","Gender","Class"], hf, hfont, bdr)
    for ri,r in enumerate(rows,2):
        for ci,val in enumerate([r[0],r[1],r[2],r[3]],1):
            cell=ws.cell(row=ri,column=ci,value=val); cell.border=bdr
            if ri%2==0: cell.fill=PatternFill("solid",fgColor="EBF5FB")
    for col,w in zip("ABCD",[22,22,12,24]): ws.column_dimensions[col].width=w
    path="students_export.xlsx"; wb.save(path)
    return send_file(path,as_attachment=True,download_name="students.xlsx")

@app.route("/import_students", methods=["POST"])
@login_required
def import_students():
    if "excel_file" not in request.files: return redirect("/students")
    file = request.files["excel_file"]
    if file.filename == "": return redirect("/students")
    filepath = os.path.join(app.config["UPLOAD_FOLDER"], secure_filename(file.filename))
    file.save(filepath)
    wb = openpyxl.load_workbook(filepath); ws = wb.active
    conn = get_db(); imported=duplicate=invalid_class=skipped=0
    for row in ws.iter_rows(min_row=2,values_only=True):
        if not row or all(v is None for v in row): continue
        lastname  = str(row[0]).strip() if row[0] else None
        firstname = str(row[1]).strip() if row[1] else None
        gender    = str(row[2]).strip() if len(row)>2 and row[2] else "Male"
        if gender not in ("Male","Female"): gender = "Male"
        cls_name  = str(row[3]).strip() if len(row)>3 and row[3] else (str(row[2]).strip() if row[2] else None)
        # Support old format (3 cols: Last,First,Class) and new (4 cols: Last,First,Gender,Class)
        if len(row) <= 3:
            cls_name = str(row[2]).strip() if row[2] else None
            gender   = "Male"
        if not lastname or not firstname or not cls_name: skipped+=1; continue
        cls = conn.execute("SELECT id FROM classes WHERE class_name=?",(cls_name,)).fetchone()
        if not cls: invalid_class+=1; continue
        if conn.execute("SELECT id FROM students WHERE lastname=? AND firstname=? AND class_id=?",
                        (lastname,firstname,cls["id"])).fetchone():
            duplicate+=1; continue
        conn.execute("INSERT INTO students (lastname,firstname,gender,class_id) VALUES (?,?,?,?)",
                     (lastname,firstname,gender,cls["id"])); imported+=1
    conn.commit(); conn.close()
    return render_template("import_result.html",
        imported=imported,duplicate=duplicate,invalid_class=invalid_class,skipped=skipped)

# ─────────────────────────────────────────
# ATTENDANCE  (AM / PM sessions)
# ─────────────────────────────────────────
@app.route("/attendance", methods=["GET", "POST"])
@login_required
def attendance():
    conn = get_db(); msg = msg_type = None
    if request.method == "POST":
        class_id = request.form["class_id"]
        att_date = request.form.get("att_date", datetime.now().strftime("%Y-%m-%d"))
        att_sess = request.form.get("att_session", "AM")
        att_time = datetime.now().strftime("%H:%M:%S")
        saved = 0
        for key in request.form:
            if key.startswith("status_"):
                sid     = key.replace("status_","")
                status  = request.form[key]
                remarks = request.form.get(f"remarks_{sid}","")
                ex = conn.execute(
                    "SELECT id FROM attendance WHERE attendance_date=? AND student_id=? AND session=?",
                    (att_date,sid,att_sess)).fetchone()
                if ex:
                    conn.execute("UPDATE attendance SET status=?,remarks=?,attendance_time=? WHERE id=?",
                                 (status,remarks,att_time,ex["id"]))
                else:
                    conn.execute("""INSERT INTO attendance
                        (attendance_date,attendance_time,session,student_id,class_id,status,remarks)
                        VALUES (?,?,?,?,?,?,?)""",
                        (att_date,att_time,att_sess,sid,class_id,status,remarks))
                saved+=1
        conn.commit()
        msg=f"Attendance ({att_sess}) saved for {saved} student(s) on {att_date}."; msg_type="success"

    classes        = conn.execute("SELECT id,class_name FROM classes ORDER BY class_name").fetchall()
    selected_class = request.args.get("class_id","")
    att_date       = request.args.get("att_date", datetime.now().strftime("%Y-%m-%d"))
    att_session    = request.args.get("att_session","AM")
    students=[]; existing={}; remarks={}; already_recorded=False
    if selected_class:
        att_sort = request.args.get("sort","lastname")
        att_sort_sql = "gender, lastname, firstname" if att_sort=="gender" else "lastname, firstname"
        students = conn.execute(f"""SELECT id,lastname,firstname,gender FROM students
            WHERE class_id=? ORDER BY {att_sort_sql}""", (selected_class,)).fetchall()
        records = conn.execute(
            "SELECT student_id,status,remarks FROM attendance WHERE class_id=? AND attendance_date=? AND session=?",
            (selected_class,att_date,att_session)).fetchall()
        if records:
            already_recorded=True
            for r in records:
                existing[str(r["student_id"])]=r["status"]
                remarks[str(r["student_id"])]=r["remarks"] or ""
    conn.close()
    return render_template("attendance.html",
        classes=classes,students=students,selected_class=selected_class,
        att_date=att_date,att_session=att_session,
        existing=existing,remarks=remarks,already_recorded=already_recorded,
        att_sort=locals().get("att_sort","lastname"),
        msg=msg,msg_type=msg_type)

@app.route("/attendance_records")
@login_required
def attendance_records():
    conn = get_db()
    classes        = conn.execute("SELECT id,class_name FROM classes ORDER BY class_name").fetchall()
    selected_class = request.args.get("class_id","")
    selected_date  = request.args.get("date","")
    selected_sess  = request.args.get("session","")
    query = """SELECT a.attendance_date,s.lastname,s.firstname,a.status,a.remarks,c.class_name,a.session
        FROM attendance a JOIN students s ON a.student_id=s.id JOIN classes c ON a.class_id=c.id WHERE 1=1"""
    params=[]
    if selected_class: query+=" AND a.class_id=?"; params.append(selected_class)
    if selected_date:  query+=" AND a.attendance_date=?"; params.append(selected_date)
    if selected_sess:  query+=" AND a.session=?"; params.append(selected_sess)
    query+=" ORDER BY a.attendance_date DESC,a.session,s.lastname"
    records=conn.execute(query,params).fetchall(); conn.close()
    return render_template("attendance_records.html",
        classes=classes,records=records,
        selected_class=selected_class,selected_date=selected_date,selected_sess=selected_sess)

@app.route("/export_attendance")
@login_required
def export_attendance():
    conn=get_db()
    sc_arg=request.args.get("class_id",""); sd=request.args.get("date",""); ss=request.args.get("session","")
    query="""SELECT a.attendance_date,s.lastname,s.firstname,c.class_name,a.session,a.status,a.remarks
        FROM attendance a JOIN students s ON a.student_id=s.id JOIN classes c ON a.class_id=c.id WHERE 1=1"""
    params=[]
    if sc_arg: query+=" AND a.class_id=?"; params.append(sc_arg)
    if sd:     query+=" AND a.attendance_date=?"; params.append(sd)
    if ss:     query+=" AND a.session=?"; params.append(ss)
    rows=conn.execute(query+" ORDER BY a.attendance_date,a.session,s.lastname",params).fetchall(); conn.close()
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="Attendance"
    hf=PatternFill("solid",fgColor="1A5276"); hfont=Font(bold=True,color="FFFFFF"); bdr=make_border()
    excel_header(ws,["Date","Class","Session","Last Name","First Name","Status","Remarks"],hf,hfont,bdr)
    sc={"Present":"D4EDDA","Absent":"F8D7DA","Late":"FFF3CD","Excused":"CCE5FF"}
    for ri,r in enumerate(rows,2):
        for ci,val in enumerate([r[0],r[3],r[4],r[1],r[2],r[5],r[6] or ""],1):
            cell=ws.cell(row=ri,column=ci,value=val); cell.border=bdr
            if ci==6: cell.fill=PatternFill("solid",fgColor=sc.get(val,"FFFFFF")); cell.font=Font(bold=True)
    for col,w in zip("ABCDEFG",[14,22,10,20,20,12,20]): ws.column_dimensions[col].width=w
    path="attendance_export.xlsx"; wb.save(path)
    return send_file(path,as_attachment=True,download_name="attendance.xlsx")

# ─────────────────────────────────────────
# SUBJECTS
# ─────────────────────────────────────────
@app.route("/add_subject", methods=["POST"])
@login_required
def add_subject():
    name=request.form.get("subject_name","").strip()
    if name:
        conn=get_db()
        if not conn.execute("SELECT id FROM subjects WHERE subject_name=?",(name,)).fetchone():
            conn.execute("INSERT INTO subjects (subject_name) VALUES (?)",(name,)); conn.commit()
        conn.close()
    return redirect(request.referrer or "/class_record")

# ─────────────────────────────────────────
# GRADE SETTINGS (percentage per class/subject/period)
# ─────────────────────────────────────────
@app.route("/grade_settings", methods=["GET", "POST"])
@login_required
def grade_settings():
    conn=get_db(); msg=msg_type=None
    if request.method=="POST":
        class_id=request.form["class_id"]
        subject =request.form["subject"]
        period  =request.form["period"]
        ww_pct  =float(request.form.get("ww_pct",30))
        pt_pct  =float(request.form.get("pt_pct",50))
        exam_pct=float(request.form.get("exam_pct",20))
        total=ww_pct+pt_pct+exam_pct
        if abs(total-100)>0.01:
            msg=f"Percentages must add up to 100% (got {total}%)."; msg_type="danger"
        else:
            conn.execute("""INSERT INTO grade_settings (class_id,subject,period,ww_pct,pt_pct,exam_pct)
                VALUES (?,?,?,?,?,?)
                ON CONFLICT(class_id,subject,period) DO UPDATE SET
                ww_pct=excluded.ww_pct, pt_pct=excluded.pt_pct, exam_pct=excluded.exam_pct""",
                (class_id,subject,period,ww_pct,pt_pct,exam_pct))
            conn.commit()
            recompute_all_grades(conn,class_id,subject,period)
            msg="Settings saved and grades recomputed."; msg_type="success"
    classes  =conn.execute("SELECT id,class_name FROM classes ORDER BY class_name").fetchall()
    subjects =[r["subject_name"] for r in conn.execute("SELECT DISTINCT subject_name FROM subjects ORDER BY subject_name").fetchall()]
    sel_class=request.args.get("class_id",""); sel_sub=request.args.get("subject",""); sel_period=request.args.get("period","1st Quarter")
    current_settings=None
    if sel_class and sel_sub:
        current_settings=conn.execute(
            "SELECT * FROM grade_settings WHERE class_id=? AND subject=? AND period=?",
            (sel_class,sel_sub,sel_period)).fetchone()
    conn.close()
    return render_template("grade_settings.html",
        classes=classes,subjects=subjects,
        selected_class=sel_class,selected_subject=sel_sub,selected_period=sel_period,
        current_settings=current_settings,msg=msg,msg_type=msg_type)

# ─────────────────────────────────────────
# CLASS RECORD  (quiz/oral/exam entry)
# ─────────────────────────────────────────
@app.route("/class_record")
@login_required
def class_record():
    conn=get_db()
    classes  =conn.execute("SELECT id,class_name FROM classes ORDER BY class_name").fetchall()
    subjects =[r["subject_name"] for r in conn.execute("SELECT DISTINCT subject_name FROM subjects ORDER BY subject_name").fetchall()]
    sel_class=request.args.get("class_id",""); sel_sub=request.args.get("subject",""); sel_period=request.args.get("period","1st Quarter")
    students=[]; quiz_items={}; scores={}; settings=None; grades_map={}

    if sel_class and sel_sub:
        cr_sort = request.args.get("sort","lastname")
        cr_sort_sql = "gender, lastname, firstname" if cr_sort=="gender" else "lastname, firstname"
        students=conn.execute(f"""SELECT id,lastname,firstname,gender FROM students
            WHERE class_id=? ORDER BY {cr_sort_sql}""",(sel_class,)).fetchall()

        settings=conn.execute(
            "SELECT ww_pct,pt_pct,exam_pct FROM grade_settings WHERE class_id=? AND subject=? AND period=?",
            (sel_class,sel_sub,sel_period)).fetchone()
        if not settings:
            settings={"ww_pct":30,"pt_pct":50,"exam_pct":20}

        for cat in ["WW","PT","Exam"]:
            items=conn.execute("""SELECT * FROM quiz_items
                WHERE class_id=? AND subject=? AND period=? AND category=?
                ORDER BY item_no""",(sel_class,sel_sub,sel_period,cat)).fetchall()
            quiz_items[cat]=items

        # Scores: keyed as scores[student_id][quiz_item_id]
        if students:
            sids=tuple(s["id"] for s in students)
            all_item_ids=[i["id"] for cat_items in quiz_items.values() for i in cat_items]
            if all_item_ids:
                ph=",".join("?" for _ in all_item_ids)
                all_scores=conn.execute(
                    f"SELECT quiz_item_id,student_id,score FROM quiz_scores WHERE quiz_item_id IN ({ph})",
                    all_item_ids).fetchall()
                for sc in all_scores:
                    scores.setdefault(sc["student_id"],{})[sc["quiz_item_id"]]=sc["score"]

        for g in conn.execute("""SELECT student_id,ww_total,pt_total,exam_total,initial_grade,transmuted_grade
            FROM grades WHERE class_id=? AND subject=? AND period=?""",
            (sel_class,sel_sub,sel_period)).fetchall():
            grades_map[g["student_id"]]=dict(g)

    conn.close()
    return render_template("class_record.html",
        classes=classes,subjects=subjects,students=students,
        quiz_items=quiz_items,scores=scores,grades_map=grades_map,
        settings=settings,sel_class=sel_class,sel_sub=sel_sub,sel_period=sel_period,
        cr_sort=locals().get("cr_sort","lastname"))

@app.route("/class_record/save_scores", methods=["POST"])
@login_required
def save_scores():
    """Save quiz scores and recompute grades."""
    conn=get_db()
    class_id=request.form["class_id"]; subject=request.form["subject"]; period=request.form["period"]
    # score fields: score_{quiz_item_id}_{student_id}
    for key in request.form:
        if key.startswith("score_"):
            parts=key.split("_")
            if len(parts)!=3: continue
            qid=int(parts[1]); sid=int(parts[2])
            raw=request.form[key].strip()
            score=float(raw) if raw else None
            ex=conn.execute("SELECT id FROM quiz_scores WHERE quiz_item_id=? AND student_id=?",(qid,sid)).fetchone()
            if ex:
                conn.execute("UPDATE quiz_scores SET score=? WHERE id=?",(score,ex["id"]))
            else:
                conn.execute("INSERT INTO quiz_scores (quiz_item_id,student_id,score) VALUES (?,?,?)",(qid,sid,score))
    conn.commit()
    recompute_all_grades(conn,class_id,subject,period)
    conn.close()
    return redirect(f"/class_record?class_id={class_id}&subject={subject}&period={period}")

@app.route("/class_record/add_item", methods=["POST"])
@login_required
def add_quiz_item():
    conn=get_db()
    class_id   =request.form["class_id"]
    subject    =request.form["subject"]
    period     =request.form["period"]
    category   =request.form["category"]   # WW, PT, Exam
    total_items=int(request.form.get("total_items",10))
    title      =request.form.get("title","").strip()
    # next item_no for this category
    last=conn.execute("""SELECT MAX(item_no) FROM quiz_items
        WHERE class_id=? AND subject=? AND period=? AND category=?""",
        (class_id,subject,period,category)).fetchone()[0]
    item_no=(last or 0)+1
    conn.execute("""INSERT OR IGNORE INTO quiz_items
        (class_id,subject,period,category,item_no,title,total_items)
        VALUES (?,?,?,?,?,?,?)""",
        (class_id,subject,period,category,item_no,title or f"{category}{item_no}",total_items))
    conn.commit(); conn.close()
    return redirect(f"/class_record?class_id={class_id}&subject={subject}&period={period}")

@app.route("/class_record/delete_item/<int:item_id>")
@login_required
def delete_quiz_item(item_id):
    conn=get_db()
    item=conn.execute("SELECT * FROM quiz_items WHERE id=?",(item_id,)).fetchone()
    if item:
        conn.execute("DELETE FROM quiz_scores WHERE quiz_item_id=?",(item_id,))
        conn.execute("DELETE FROM quiz_items WHERE id=?",(item_id,))
        conn.commit()
        recompute_all_grades(conn,item["class_id"],item["subject"],item["period"])
    conn.close()
    return redirect(request.referrer or "/class_record")

@app.route("/class_record/update_item", methods=["POST"])
@login_required
def update_quiz_item():
    """Update total_items and title of a quiz item."""
    conn=get_db()
    item_id    =int(request.form["item_id"])
    total_items=int(request.form["total_items"])
    title      =request.form.get("title","").strip()
    item=conn.execute("SELECT * FROM quiz_items WHERE id=?",(item_id,)).fetchone()
    if item:
        conn.execute("UPDATE quiz_items SET total_items=?,title=? WHERE id=?",(total_items,title,item_id))
        conn.commit()
        recompute_all_grades(conn,item["class_id"],item["subject"],item["period"])
    conn.close()
    return redirect(request.referrer or "/class_record")

@app.route("/export_class_record")
@login_required
def export_class_record():
    conn=get_db()
    class_id=request.args.get("class_id",""); subject=request.args.get("subject",""); period=request.args.get("period","1st Quarter")
    if not class_id or not subject:
        conn.close(); return redirect("/class_record")

    students=conn.execute("""SELECT id,lastname,firstname,gender FROM students
        WHERE class_id=? ORDER BY lastname,firstname""",(class_id,)).fetchall()
    settings=conn.execute("SELECT ww_pct,pt_pct,exam_pct FROM grade_settings WHERE class_id=? AND subject=? AND period=?",
        (class_id,subject,period)).fetchone()
    ww_pct=settings["ww_pct"] if settings else 30
    pt_pct=settings["pt_pct"] if settings else 50
    exam_pct=settings["exam_pct"] if settings else 20

    quiz_items={}
    for cat in ["WW","PT","Exam"]:
        quiz_items[cat]=conn.execute("""SELECT * FROM quiz_items
            WHERE class_id=? AND subject=? AND period=? AND category=?
            ORDER BY item_no""",(class_id,subject,period,cat)).fetchall()

    all_item_ids=[i["id"] for cat_items in quiz_items.values() for i in cat_items]
    scores={}
    if all_item_ids:
        ph=",".join("?" for _ in all_item_ids)
        for sc in conn.execute(f"SELECT quiz_item_id,student_id,score FROM quiz_scores WHERE quiz_item_id IN ({ph})",all_item_ids).fetchall():
            scores.setdefault(sc["student_id"],{})[sc["quiz_item_id"]]=sc["score"]

    grades_map={}
    for g in conn.execute("SELECT student_id,ww_total,pt_total,exam_total,initial_grade,transmuted_grade FROM grades WHERE class_id=? AND subject=? AND period=?",(class_id,subject,period)).fetchall():
        grades_map[g["student_id"]]=dict(g)

    cls_name=conn.execute("SELECT class_name FROM classes WHERE id=?",(class_id,)).fetchone()
    conn.close()

    wb=openpyxl.Workbook(); ws=wb.active
    ws.title=f"{period[:3]} Record"
    hf=PatternFill("solid",fgColor="1A5276"); hfont=Font(bold=True,color="FFFFFF")
    ww_fill=PatternFill("solid",fgColor="E8F8F5"); pt_fill=PatternFill("solid",fgColor="FEF9E7"); ex_fill=PatternFill("solid",fgColor="FDF2F8")
    bdr=make_border()

    # Title row
    ws.merge_cells("A1:B2")
    ws["A1"]=f"Class Record — {cls_name['class_name'] if cls_name else ''}"
    ws["A1"].font=Font(bold=True,size=13); ws["A1"].alignment=Alignment(horizontal="center",vertical="center")
    ws.merge_cells("C1:D2")
    ws["C1"]=f"Subject: {subject}   Period: {period}"
    ws["C1"].font=Font(bold=True); ws["C1"].alignment=Alignment(horizontal="left",vertical="center")

    col=3
    cat_starts={}
    for cat,fill,pct in [("WW",ww_fill,ww_pct),("PT",pt_fill,pt_pct),("Exam",ex_fill,exam_pct)]:
        items=quiz_items[cat]
        if not items: continue
        cat_starts[cat]=col
        start_col=col
        for item in items:
            ws.cell(row=3,column=col,value=item["title"]).font=Font(bold=True)
            ws.cell(row=3,column=col).fill=fill
            ws.cell(row=3,column=col).border=bdr
            ws.cell(row=3,column=col).alignment=Alignment(horizontal="center")
            ws.cell(row=4,column=col,value=f"/{item['total_items']}").fill=fill
            ws.cell(row=4,column=col).border=bdr
            ws.cell(row=4,column=col).alignment=Alignment(horizontal="center")
            col+=1
        # subtotal col
        ws.cell(row=3,column=col,value=f"{cat} ({pct}%)").font=Font(bold=True,color="FFFFFF")
        ws.cell(row=3,column=col).fill=hf; ws.cell(row=3,column=col).border=bdr
        ws.cell(row=3,column=col).alignment=Alignment(horizontal="center")
        ws.merge_cells(start_row=3,start_column=col,end_row=4,end_column=col)
        col+=1

    ws.cell(row=3,column=col,value="Initial\nGrade").font=Font(bold=True,color="FFFFFF")
    ws.cell(row=3,column=col).fill=PatternFill("solid",fgColor="884EA0"); ws.cell(row=3,column=col).border=bdr
    ws.cell(row=3,column=col).alignment=Alignment(horizontal="center",wrap_text=True)
    ws.merge_cells(start_row=3,start_column=col,end_row=4,end_column=col); col+=1
    ws.cell(row=3,column=col,value="Transmuted\nGrade").font=Font(bold=True,color="FFFFFF")
    ws.cell(row=3,column=col).fill=PatternFill("solid",fgColor="1E8449"); ws.cell(row=3,column=col).border=bdr
    ws.cell(row=3,column=col).alignment=Alignment(horizontal="center",wrap_text=True)
    ws.merge_cells(start_row=3,start_column=col,end_row=4,end_column=col)

    ws.cell(row=3,column=1,value="#").fill=hf; ws.cell(row=3,column=1).font=hfont; ws.cell(row=3,column=1).border=bdr
    ws.merge_cells(start_row=3,start_column=1,end_row=4,end_column=1)
    ws.cell(row=3,column=2,value="Student Name").fill=hf; ws.cell(row=3,column=2).font=hfont; ws.cell(row=3,column=2).border=bdr
    ws.merge_cells(start_row=3,start_column=2,end_row=4,end_column=2)

    for ri,s in enumerate(students,5):
        sid=s["id"]; g=grades_map.get(sid,{})
        ws.cell(row=ri,column=1,value=ri-4).border=bdr
        ws.cell(row=ri,column=2,value=f"{s['lastname']}, {s['firstname']}").border=bdr
        if ri%2==0: ws.cell(row=ri,column=2).fill=PatternFill("solid",fgColor="EBF5FB")
        c=3
        for cat,fill,_ in [("WW",ww_fill,None),("PT",pt_fill,None),("Exam",ex_fill,None)]:
            items=quiz_items[cat]
            if not items: continue
            for item in items:
                sc=scores.get(sid,{}).get(item["id"])
                cell=ws.cell(row=ri,column=c,value=sc if sc is not None else ""); cell.border=bdr; cell.fill=fill
                cell.alignment=Alignment(horizontal="center"); c+=1
            # subtotal
            cat_key={"WW":"ww_total","PT":"pt_total","Exam":"exam_total"}[cat]
            val=g.get(cat_key)
            cell=ws.cell(row=ri,column=c,value=round(val,2) if val else ""); cell.border=bdr
            cell.fill=PatternFill("solid",fgColor="D5D8DC"); cell.font=Font(bold=True)
            cell.alignment=Alignment(horizontal="center"); c+=1
        ig=g.get("initial_grade"); tg=g.get("transmuted_grade")
        cell=ws.cell(row=ri,column=c,value=round(ig,2) if ig else ""); cell.border=bdr
        cell.alignment=Alignment(horizontal="center"); c+=1
        cell=ws.cell(row=ri,column=c,value=tg or ""); cell.border=bdr; cell.font=Font(bold=True)
        cell.fill=PatternFill("solid",fgColor="D4EDDA" if tg and tg>=75 else ("F8D7DA" if tg else "FFFFFF"))
        cell.alignment=Alignment(horizontal="center")

    ws.column_dimensions["A"].width=5; ws.column_dimensions["B"].width=24
    for i in range(3,col+1): ws.column_dimensions[chr(64+i) if col<=26 else f"A{chr(64+i-26)}"].width=10

    path="class_record_export.xlsx"; wb.save(path)
    return send_file(path,as_attachment=True,download_name=f"class_record_{subject}_{period}.xlsx")

# ─────────────────────────────────────────
# OLD GRADES (kept for compatibility)
# ─────────────────────────────────────────
@app.route("/grades")
@login_required
def grades():
    """Redirect to class_record — the new grade entry system."""
    return redirect("/class_record?" + request.query_string.decode())

# ─────────────────────────────────────────
# REPORTS
# ─────────────────────────────────────────
@app.route("/reports")
@login_required
def reports():
    conn=get_db()
    classes  =conn.execute("SELECT id,class_name FROM classes ORDER BY class_name").fetchall()
    subjects =[r["subject_name"] for r in conn.execute("SELECT DISTINCT subject_name FROM subjects ORDER BY subject_name").fetchall()]
    sel_class=request.args.get("class_id",""); sel_sub=request.args.get("subject",""); sel_period=request.args.get("period","")
    report_rows=[]; grade_summary=None; att_summary=[]

    if sel_class or sel_sub:
        query="""SELECT s.lastname,s.firstname,c.class_name,g.subject,g.period,
                   g.ww_total,g.pt_total,g.exam_total,g.initial_grade,g.transmuted_grade
            FROM grades g JOIN students s ON g.student_id=s.id JOIN classes c ON g.class_id=c.id WHERE 1=1"""
        params=[]
        if sel_class:  query+=" AND g.class_id=?"; params.append(sel_class)
        if sel_sub:    query+=" AND g.subject=?";  params.append(sel_sub)
        if sel_period: query+=" AND g.period=?";   params.append(sel_period)
        rows=conn.execute(query+" ORDER BY g.period,s.lastname",params).fetchall()
        report_rows=[dict(r) for r in rows]
        finals=[r["transmuted_grade"] for r in rows if r["transmuted_grade"] is not None]
        if finals:
            grade_summary={"passed":sum(1 for f in finals if f>=75),
                           "failed":sum(1 for f in finals if f<75),
                           "avg":round(sum(finals)/len(finals),2),"highest":max(finals)}

    if sel_class:
        stlist=conn.execute("SELECT id,lastname,firstname,gender FROM students WHERE class_id=? ORDER BY lastname",(sel_class,)).fetchall()
        cn_row=conn.execute("SELECT class_name FROM classes WHERE id=?",(sel_class,)).fetchone()
        cn=cn_row["class_name"] if cn_row else ""
        for s in stlist:
            counts=conn.execute("SELECT status,COUNT(*) as cnt FROM attendance WHERE student_id=? GROUP BY status",(s["id"],)).fetchall()
            cm={r["status"]:r["cnt"] for r in counts}; total=sum(cm.values())
            att_summary.append({"lastname":s["lastname"],"firstname":s["firstname"],"gender":s["gender"],"class_name":cn,
                "present":cm.get("Present",0),"absent":cm.get("Absent",0),
                "late":cm.get("Late",0),"excused":cm.get("Excused",0),"total":total})
    conn.close()
    return render_template("reports.html",
        classes=classes,subjects=subjects,
        selected_class=sel_class,selected_subject=sel_sub,selected_period=sel_period,
        report_rows=report_rows,grade_summary=grade_summary,att_summary=att_summary)

@app.route("/export_report")
@login_required
def export_report():
    conn=get_db()
    sel_class=request.args.get("class_id",""); sel_sub=request.args.get("subject",""); sel_period=request.args.get("period","")
    query="""SELECT s.lastname,s.firstname,c.class_name,g.subject,g.period,
               g.ww_total,g.pt_total,g.exam_total,g.initial_grade,g.transmuted_grade
        FROM grades g JOIN students s ON g.student_id=s.id JOIN classes c ON g.class_id=c.id WHERE 1=1"""
    params=[]
    if sel_class:  query+=" AND g.class_id=?"; params.append(sel_class)
    if sel_sub:    query+=" AND g.subject=?";  params.append(sel_sub)
    if sel_period: query+=" AND g.period=?";   params.append(sel_period)
    rows=conn.execute(query+" ORDER BY g.period,s.lastname",params).fetchall(); conn.close()
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="Report"
    hf=PatternFill("solid",fgColor="1A5276"); hfont=Font(bold=True,color="FFFFFF"); bdr=make_border()
    excel_header(ws,["Last Name","First Name","Class","Subject","Period","WW Total","PT Total","Exam Total","Initial Grade","Transmuted Grade","Remarks"],hf,hfont,bdr)
    for ri,r in enumerate(rows,2):
        tg=r["transmuted_grade"]; remark="PASSED" if tg and tg>=75 else ("FAILED" if tg else "")
        vals=[r["lastname"],r["firstname"],r["class_name"],r["subject"],r["period"],
              r["ww_total"],r["pt_total"],r["exam_total"],r["initial_grade"],tg,remark]
        for ci,val in enumerate(vals,1):
            cell=ws.cell(row=ri,column=ci,value=round(val,2) if isinstance(val,float) else val); cell.border=bdr
            if ri%2==0: cell.fill=PatternFill("solid",fgColor="EBF5FB")
            if ci==10 and tg: cell.font=Font(bold=True); cell.fill=PatternFill("solid",fgColor="D4EDDA" if tg>=75 else "F8D7DA")
    for col,w in zip("ABCDEFGHIJK",[20,20,22,18,14,10,10,10,12,14,10]): ws.column_dimensions[col].width=w
    path="report_export.xlsx"; wb.save(path)
    return send_file(path,as_attachment=True,download_name="report.xlsx")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
