from flask import Flask, render_template, request, redirect, url_for, session, send_file, flash
import pandas as pd
import json
import os
import io
from datetime import datetime

app = Flask(__name__)
app.secret_key = 'supersecretkey'

# ---------------- CONFIG ---------------- #
students_json = "students.json"
attendance_file = "attendance.csv"

# ✅ Ensure attendance file exists with correct columns
if not os.path.exists(attendance_file) or os.path.getsize(attendance_file) == 0:
    pd.DataFrame(columns=[
        "Timestamp", "Date", "Teacher", "Section",
        "Roll No", "Name", "Class", "Status"
    ]).to_csv(attendance_file, index=False)

# ✅ User credentials
USERS = {
    "admin": {"password": "admin123", "role": "admin"},
    "teacher1": {"password": "t1", "role": "teacher", "section": "K23AB"},
    "teacher2": {"password": "t2", "role": "teacher", "section": "K23AC"},
    "teacher3": {"password": "t3", "role": "teacher", "section": "K23AD"},
    "teacher4": {"password": "t4", "role": "teacher", "section": "K23AE"},
    "teacher5": {"password": "t5", "role": "teacher", "section": "K23AZ"},
}

# ---------------- ROUTES ---------------- #

@app.route('/')
def home():
    if 'username' in session:
        if session['role'] == 'teacher':
            return redirect(url_for('mark_attendance'))
        elif session['role'] == 'admin':
            return redirect(url_for('admin_dashboard'))
    return redirect(url_for('login'))


# 🔐 Login
@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        user = USERS.get(username)

        if user and user['password'] == password:
            session['username'] = username
            session['role'] = user['role']
            if user['role'] == 'teacher':
                session['section'] = user['section']
            return redirect(url_for('admin_dashboard' if user['role'] == 'admin' else 'mark_attendance'))
        else:
            error = "Invalid username or password!"
    return render_template('login.html', error=error)


# 🚪 Logout
@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


# 👩‍🏫 Teacher — Mark Attendance
@app.route('/mark', methods=['GET', 'POST'])
def mark_attendance():
    if 'role' not in session or session['role'] != 'teacher':
        return redirect(url_for('login'))

    if not os.path.exists(students_json):
        flash("❌ Student data file missing!")
        return redirect(url_for('logout'))

    with open(students_json, 'r') as f:
        students = json.load(f)

    today = datetime.now().strftime("%Y-%m-%d")
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    teacher_name = session['username']
    section_name = session['section']

    if request.method == 'POST':
        present_rolls = request.form.getlist('present')

        records = []
        for student in students:
            status = "Present" if str(student["Roll No"]) in present_rolls else "Absent"
            records.append({
                "Timestamp": timestamp,
                "Date": today,
                "Teacher": teacher_name,
                "Section": section_name,
                "Roll No": student["Roll No"],
                "Name": student["Name"],
                "Class": student["Class"],
                "Status": status
            })

        new_df = pd.DataFrame(records)

        # ✅ Safely read old CSV and merge
        if os.path.exists(attendance_file) and os.path.getsize(attendance_file) > 0:
            try:
                attendance_df = pd.read_csv(attendance_file)
            except pd.errors.EmptyDataError:
                attendance_df = pd.DataFrame(columns=[
                    "Timestamp", "Date", "Teacher", "Section",
                    "Roll No", "Name", "Class", "Status"
                ])
        else:
            attendance_df = pd.DataFrame(columns=[
                "Timestamp", "Date", "Teacher", "Section",
                "Roll No", "Name", "Class", "Status"
            ])

        attendance_df = pd.concat([attendance_df, new_df], ignore_index=True)
        attendance_df.to_csv(attendance_file, index=False)

        flash(f"✅ Attendance submitted successfully by {teacher_name} for {section_name} at {timestamp}")
        return redirect(url_for('mark_attendance'))

    return render_template('index.html', students=students, today=today, teacher=teacher_name, section=section_name)


# 💾 Download Excel for Teacher
@app.route('/download_excel')
def download_excel():
    if 'role' not in session or session['role'] != 'teacher':
        return redirect(url_for('login'))

    try:
        df = pd.read_csv(attendance_file)
    except pd.errors.EmptyDataError:
        flash("No attendance data available yet.")
        return redirect(url_for('mark_attendance'))

    teacher = session['username']
    section = session['section']
    teacher_data = df[(df["Teacher"] == teacher) & (df["Section"] == section)]

    if teacher_data.empty:
        flash("No attendance records found for you.")
        return redirect(url_for('mark_attendance'))

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        teacher_data.to_excel(writer, index=False, sheet_name='Attendance')

    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f"{teacher}_{section}_attendance.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


# 🧮 Admin Dashboard
@app.route('/admin')
def admin_dashboard():
    if 'role' not in session or session['role'] != 'admin':
        return redirect(url_for('login'))

    if not os.path.exists(attendance_file) or os.path.getsize(attendance_file) == 0:
        return render_template('admin.html', teachers=None, latest=None)

    try:
        df = pd.read_csv(attendance_file)
    except pd.errors.EmptyDataError:
        return render_template('admin.html', teachers=None, latest=None)

    teachers = []
    for teacher in df['Teacher'].unique():
        t_df = df[df['Teacher'] == teacher].sort_values(by='Timestamp', ascending=False)
        section = t_df.iloc[0]['Section']
        last_time = t_df.iloc[0]['Timestamp']
        submissions = t_df['Timestamp'].nunique()

        # Each submission’s grouped data
        records = []
        for time_val, group in t_df.groupby('Timestamp'):
            records.append({
                'time': time_val,
                'data': group.to_dict(orient='records')
            })

        teachers.append({
            'teacher': teacher,
            'section': section,
            'last_time': last_time,
            'submissions': submissions,
            'records': records
        })

    # ✅ Latest submission from only the last teacher who submitted
    latest_row = df.sort_values(by='Timestamp', ascending=False).iloc[0]
    latest_teacher = latest_row['Teacher']
    latest_time = latest_row['Timestamp']
    latest_df = df[(df['Teacher'] == latest_teacher) & (df['Timestamp'] == latest_time)]

    latest_data = {
        'teacher': latest_teacher,
        'section': latest_row['Section'],
        'time': latest_time,
        'present': (latest_df['Status'] == 'Present').sum(),
        'absent': (latest_df['Status'] == 'Absent').sum(),
        'records': latest_df.to_dict(orient='records')
    }

    return render_template('admin.html', teachers=teachers, latest=latest_data)


# ---------------- RUN ---------------- #
if __name__ == '__main__':
    app.run(debug=True)
