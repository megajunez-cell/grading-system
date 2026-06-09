import sqlite3
import os

os.makedirs("database", exist_ok=True)
conn = sqlite3.connect("database/grading.db")
cur  = conn.cursor()

cur.execute("""CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT NOT NULL UNIQUE, password TEXT NOT NULL)""")

cur.execute("""CREATE TABLE IF NOT EXISTS classes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    class_name TEXT NOT NULL, school_year TEXT NOT NULL)""")

cur.execute("""CREATE TABLE IF NOT EXISTS students (
    id INTEGER PRIMARY KEY AUTOINCREMENT, student_no TEXT,
    lastname TEXT NOT NULL, firstname TEXT NOT NULL, class_id INTEGER,
    FOREIGN KEY (class_id) REFERENCES classes(id))""")

cur.execute("""CREATE TABLE IF NOT EXISTS attendance (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    attendance_date TEXT NOT NULL, attendance_time TEXT,
    student_id INTEGER NOT NULL, class_id INTEGER NOT NULL,
    status TEXT NOT NULL DEFAULT 'Present', remarks TEXT,
    FOREIGN KEY (student_id) REFERENCES students(id),
    FOREIGN KEY (class_id) REFERENCES classes(id))""")

cur.execute("""CREATE TABLE IF NOT EXISTS subjects (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    subject_name TEXT NOT NULL UNIQUE)""")

cur.execute("""CREATE TABLE IF NOT EXISTS grades (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL, class_id INTEGER NOT NULL,
    subject TEXT NOT NULL, period TEXT NOT NULL,
    written REAL, performance REAL, exam REAL, final REAL,
    FOREIGN KEY (student_id) REFERENCES students(id),
    FOREIGN KEY (class_id) REFERENCES classes(id))""")

conn.commit()

cur.execute("SELECT * FROM users WHERE username='admin'")
if cur.fetchone() is None:
    cur.execute("INSERT INTO users (username,password) VALUES (?,?)", ("admin","admin123"))
    conn.commit()
    print("Default admin: admin / admin123")

for s in ["Filipino","English","Mathematics","Science",
          "Araling Panlipunan","MAPEH","TLE","Values Education"]:
    cur.execute("INSERT OR IGNORE INTO subjects (subject_name) VALUES (?)", (s,))
conn.commit()
conn.close()
print("Database ready.")
