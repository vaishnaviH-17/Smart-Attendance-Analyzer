import os
from io import BytesIO
from datetime import datetime
from uuid import uuid4

from flask import Flask, flash, redirect, render_template, request, send_file, session, url_for
from flask_login import LoginManager, UserMixin, current_user, login_required, login_user, logout_user
from flask_mail import Mail, Message
from flask_sqlalchemy import SQLAlchemy
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from dotenv import load_dotenv
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename


load_dotenv()

app = Flask(__name__)

# Secret key is required for user sessions and flash messages.
app.config["SECRET_KEY"] = "change-this-secret-key"

# Configure SQLite database.
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///site.db"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAIL_SERVER"] = os.getenv("MAIL_SERVER", "smtp.gmail.com")
app.config["MAIL_PORT"] = int(os.getenv("MAIL_PORT", 587))
app.config["MAIL_USE_TLS"] = os.getenv("MAIL_USE_TLS", "True").lower() == "true"
app.config["MAIL_USERNAME"] = os.getenv("MAIL_USERNAME")
app.config["MAIL_PASSWORD"] = os.getenv("MAIL_PASSWORD")
app.config["MAIL_DEFAULT_SENDER"] = os.getenv("MAIL_DEFAULT_SENDER", app.config["MAIL_USERNAME"])
app.config["ATTENDANCE_WARNING_LIMIT"] = float(os.getenv("ATTENDANCE_WARNING_LIMIT", 75))

# Folder used to store uploaded Excel files.
app.config["UPLOAD_FOLDER"] = os.path.join(app.root_path, "uploads")
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024

db = SQLAlchemy(app)
mail = Mail(app)

# Configure Flask-Login.
login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "Please log in to continue."
login_manager.login_message_category = "error"


class User(db.Model, UserMixin):
    # Unique ID for each user.
    id = db.Column(db.Integer, primary_key=True)

    # Username must be unique.
    username = db.Column(db.String(100), unique=True, nullable=False)

    # Email must also be unique and is used for login.
    email = db.Column(db.String(120), unique=True, nullable=False)

    # Store the hashed password instead of plain text.
    password = db.Column(db.String(255), nullable=False)

    # This project supports only admin accounts.
    role = db.Column(db.String(20), nullable=False, default="admin")


class UploadRecord(db.Model):
    # Basic upload history for the recent files table.
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    uploaded_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    total_students = db.Column(db.Integer, nullable=False, default=0)
    present_today = db.Column(db.Integer, nullable=False, default=0)
    low_attendance_students = db.Column(db.Integer, nullable=False, default=0)
    average_attendance = db.Column(db.Float, nullable=False, default=0.0)


class EmailWarningLog(db.Model):
    # Stores a simple history of warning emails sent by the app.
    id = db.Column(db.Integer, primary_key=True)
    student_name = db.Column(db.String(150), nullable=False)
    student_email = db.Column(db.String(150), nullable=False)
    attendance_percentage = db.Column(db.Float, nullable=False)
    sent_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)


@login_manager.user_loader
def load_user(user_id):
    # Flask-Login uses this to reload the user from the session.
    return db.session.get(User, int(user_id))


def normalize_header(value):
    # Convert headers to a predictable format for easier matching.
    return str(value).strip().lower().replace(" ", "_")


def is_present_mark(value):
    # Different Excel sheets may use different words for "present".
    normalized = str(value).strip().lower()
    return normalized in {"present", "p", "yes", "y", "1", "true"}


def is_absent_mark(value):
    normalized = str(value).strip().lower()
    return normalized in {"absent", "a", "no", "n", "0", "false"}


def categorize_attendance(percentage):
    if percentage >= app.config["ATTENDANCE_WARNING_LIMIT"]:
        return "Safe"
    if percentage >= 50:
        return "Warning"
    return "Alert"


def extract_student_name(row_data, headers):
    # Try common name columns first.
    for key in ("student_name", "name", "full_name", "student", "roll_name"):
        if key in row_data and row_data[key]:
            return str(row_data[key]).strip()

    # If no known column is found, use the first non-empty text cell.
    for header in headers:
        value = row_data.get(header)
        if value is not None and str(value).strip():
            return str(value).strip()

    return "Unknown Student"


def is_mail_configured():
    return bool(app.config["MAIL_USERNAME"] and app.config["MAIL_PASSWORD"])


def send_email(to_email, student_name, attendance_percentage):
    warning_limit = app.config["ATTENDANCE_WARNING_LIMIT"]
    message = Message(
        subject="Attendance Warning",
        recipients=[to_email],
        body=render_template(
            "warning_email.txt",
            student_name=student_name,
            attendance_percentage=attendance_percentage,
            warning_limit=warning_limit,
        ),
        html=render_template(
            "warning_email.html",
            student_name=student_name,
            attendance_percentage=attendance_percentage,
            warning_limit=warning_limit,
        ),
    )
    mail.send(message)


def send_attendance_alerts(students):
    if not is_mail_configured():
        raise RuntimeError("MAIL_USERNAME and MAIL_PASSWORD must be set in the .env file.")

    sent_count = 0
    warning_limit = app.config["ATTENDANCE_WARNING_LIMIT"]

    for student in students:
        email = student.get("email")
        percentage = student.get("attendance_percentage", 0)

        if email and percentage < warning_limit:
            send_email(email, student["name"], percentage)
            db.session.add(
                EmailWarningLog(
                    student_name=student["name"],
                    student_email=email,
                    attendance_percentage=percentage,
                )
            )
            sent_count += 1

    if sent_count:
        db.session.commit()

    return sent_count


def get_header_index(headers, *candidates):
    for candidate in candidates:
        if candidate in headers:
            return headers.index(candidate)
    return None


def parse_attendance_sheet(file_path):
    # Read the uploaded workbook.
    workbook = load_workbook(file_path, data_only=True)
    sheet = workbook.active
    rows = list(sheet.iter_rows(values_only=True))

    if len(rows) < 2:
        raise ValueError("The uploaded Excel file must contain headers and at least one student row.")

    headers = [normalize_header(cell) for cell in rows[0]]
    students = []
    safe_count = 0
    warning_count = 0
    alert_count = 0
    present_today = 0
    roll_index = get_header_index(headers, "roll_no", "roll_number")
    name_index = get_header_index(headers, "student_name", "name")
    email_index = get_header_index(headers, "e-mail_id", "email_id", "email")
    total_index = get_header_index(headers, "total_classes")
    attended_index = get_header_index(headers, "attended_classes", "classes_attended", "attended")
    percentage_index = get_header_index(headers, "attendance_percentage", "attendance_%", "percentage")

    date_column_indexes = []
    if email_index is not None and total_index is not None and total_index > email_index:
        date_column_indexes = list(range(email_index + 1, total_index))

    for row in rows[1:]:
        row_data = {headers[index]: row[index] for index in range(len(headers))}

        if not any(value is not None and str(value).strip() for value in row):
            continue

        name = extract_student_name(row_data, headers)
        email = (
            str(row[email_index]).strip()
            if email_index is not None and email_index < len(row) and row[email_index]
            else ""
        )

        attended = None
        total_classes = None
        today_present = None

        if date_column_indexes:
            attendance_marks = []

            for index in date_column_indexes:
                value = row[index] if index < len(row) else None
                if value is None or str(value).strip() == "":
                    continue
                if is_present_mark(value) or is_absent_mark(value):
                    attendance_marks.append(value)

            if attendance_marks:
                attended = sum(1 for mark in attendance_marks if is_present_mark(mark))
                total_classes = len(attendance_marks)
                today_present = is_present_mark(attendance_marks[-1])
        elif "attended" in row_data and "total_classes" in row_data:
            attended = float(row_data["attended"] or 0)
            total_classes = float(row_data["total_classes"] or 0)
        elif "classes_attended" in row_data and "classes_conducted" in row_data:
            attended = float(row_data["classes_attended"] or 0)
            total_classes = float(row_data["classes_conducted"] or 0)
        elif "present" in row_data and "absent" in row_data:
            present_value = float(row_data["present"] or 0)
            absent_value = float(row_data["absent"] or 0)
            attended = present_value
            total_classes = present_value + absent_value
        else:
            identity_columns = {
                "student_name",
                "name",
                "full_name",
                "student",
                "roll_name",
                "roll_no",
                "roll_number",
                "id",
                "email",
                "department",
                "class",
                "section",
            }
            attendance_marks = []

            for header in headers:
                if header in identity_columns:
                    continue

                value = row_data.get(header)
                if value is None or str(value).strip() == "":
                    continue

                if is_present_mark(value) or is_absent_mark(value):
                    attendance_marks.append(value)

            if attendance_marks:
                attended = sum(1 for mark in attendance_marks if is_present_mark(mark))
                total_classes = len(attendance_marks)
                today_present = is_present_mark(attendance_marks[-1])

        if "today" in row_data and row_data["today"] is not None:
            today_present = is_present_mark(row_data["today"])
        elif "present_today" in row_data and row_data["present_today"] is not None:
            today_present = is_present_mark(row_data["present_today"])

        if attended is None or total_classes is None or total_classes == 0:
            continue

        percentage = round((attended / total_classes) * 100, 2)
        status = categorize_attendance(percentage)

        if status == "Safe":
            safe_count += 1
        elif status == "Warning":
            warning_count += 1
        else:
            alert_count += 1

        if today_present:
            present_today += 1

        students.append(
            {
                "name": name,
                "email": email,
                "attended": int(attended),
                "total_classes": int(total_classes),
                "attendance_percentage": percentage,
                "status": status,
            }
        )

    if not students:
        raise ValueError(
            "Could not read attendance data. Use columns like Name + Attended + Total Classes, "
            "or mark daily attendance with Present/Absent values."
        )

    average_attendance = round(
        sum(student["attendance_percentage"] for student in students) / len(students),
        2,
    )

    students.sort(key=lambda student: student["attendance_percentage"])
    low_attendance_students = [
        student
        for student in students
        if student["attendance_percentage"] < app.config["ATTENDANCE_WARNING_LIMIT"]
    ]

    return {
        "students": students,
        "summary": {
            "total_students": len(students),
            "present_today": present_today,
            "low_attendance_students": len(low_attendance_students),
            "average_attendance": average_attendance,
            "safe_count": safe_count,
            "warning_count": warning_count,
            "alert_count": alert_count,
        },
    }


def default_dashboard_data():
    # Show demo data before the first file is uploaded.
    students = [
        {"name": "Ava Johnson", "attended": 34, "total_classes": 40, "attendance_percentage": 85.0, "status": "Safe"},
        {"name": "Liam Carter", "email": "liam.carter@example.edu", "attended": 29, "total_classes": 40, "attendance_percentage": 72.5, "status": "Warning"},
        {"name": "Noah Smith", "email": "noah.smith@example.edu", "attended": 18, "total_classes": 40, "attendance_percentage": 45.0, "status": "Alert"},
        {"name": "Emma Brown", "attended": 31, "total_classes": 40, "attendance_percentage": 77.5, "status": "Safe"},
        {"name": "Sophia Davis", "email": "sophia.davis@example.edu", "attended": 23, "total_classes": 40, "attendance_percentage": 57.5, "status": "Warning"},
    ]

    return {
        "students": students,
        "summary": {
            "total_students": 320,
            "present_today": 284,
            "low_attendance_students": 18,
            "average_attendance": 81.4,
            "safe_count": 232,
            "warning_count": 70,
            "alert_count": 18,
        },
    }


def get_dashboard_data():
    # Use uploaded data when available, otherwise show a polished demo state.
    stored_data = session.get("dashboard_data")
    return stored_data if stored_data else default_dashboard_data()


def build_reports_context(attendance_data):
    # Keep Attendance Reports data grouped separately from dashboard widgets.
    return {
        "summary": attendance_data["summary"],
        "students": attendance_data["students"],
    }


def build_attendance_template():
    workbook = load_workbook(BytesIO(), data_only=False) if False else None
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Attendance"

    starter_dates = ["01-May-2026", "02-May-2026", "03-May-2026", "04-May-2026", "05-May-2026"]
    headers = [
        "Roll No",
        "Student Name",
        "E-mail ID",
        *starter_dates,
        "Total Classes",
        "Attended Classes",
        "Attendance Percentage",
    ]

    header_fill = PatternFill(fill_type="solid", fgColor="1E3A5F")
    accent_fill = PatternFill(fill_type="solid", fgColor="2A6FA8")
    header_font = Font(color="FFFFFF", bold=True)
    thin_border = Border(
        left=Side(style="thin", color="D9E2F2"),
        right=Side(style="thin", color="D9E2F2"),
        top=Side(style="thin", color="D9E2F2"),
        bottom=Side(style="thin", color="D9E2F2"),
    )

    for column_index, header in enumerate(headers, start=1):
        cell = sheet.cell(row=1, column=column_index, value=header)
        cell.font = header_font
        cell.fill = accent_fill if 4 <= column_index <= 3 + len(starter_dates) else header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    sample_rows = [
        ["101", "Ava Johnson", "ava.johnson@example.edu", "P", "P", "A", "P", "P"],
        ["102", "Liam Carter", "liam.carter@example.edu", "P", "A", "P", "P", "A"],
        ["103", "Noah Smith", "noah.smith@example.edu", "A", "A", "P", "A", "P"],
    ]

    start_date_column = 4
    end_date_column = 3 + len(starter_dates)
    total_column = end_date_column + 1
    attended_column = end_date_column + 2
    percentage_column = end_date_column + 3

    for row_number, sample in enumerate(sample_rows, start=2):
        for column_index, value in enumerate(sample, start=1):
            cell = sheet.cell(row=row_number, column=column_index, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")

        sheet.cell(
            row=row_number,
            column=total_column,
            value=f'=COUNTIF({get_column_letter(start_date_column)}{row_number}:{get_column_letter(end_date_column)}{row_number},"<>")',
        ).border = thin_border
        sheet.cell(
            row=row_number,
            column=attended_column,
            value=f'=COUNTIF({get_column_letter(start_date_column)}{row_number}:{get_column_letter(end_date_column)}{row_number},"P")',
        ).border = thin_border
        percentage_cell = sheet.cell(
            row=row_number,
            column=percentage_column,
            value=f'=IF({get_column_letter(total_column)}{row_number}=0,0,{get_column_letter(attended_column)}{row_number}/{get_column_letter(total_column)}{row_number})',
        )
        percentage_cell.number_format = "0.00%"
        percentage_cell.border = thin_border

    for row_number in range(2, 202):
        sheet.cell(
            row=row_number,
            column=total_column,
            value=f'=COUNTIF({get_column_letter(start_date_column)}{row_number}:{get_column_letter(total_column - 1)}{row_number},"<>")',
        ).border = thin_border
        sheet.cell(
            row=row_number,
            column=attended_column,
            value=f'=COUNTIF({get_column_letter(start_date_column)}{row_number}:{get_column_letter(total_column - 1)}{row_number},"P")',
        ).border = thin_border
        percentage_cell = sheet.cell(
            row=row_number,
            column=percentage_column,
            value=f'=IF({get_column_letter(total_column)}{row_number}=0,0,{get_column_letter(attended_column)}{row_number}/{get_column_letter(total_column)}{row_number})',
        )
        percentage_cell.number_format = "0.00%"
        percentage_cell.border = thin_border

    for column_letter, width in {
        "A": 14,
        "B": 24,
        "C": 30,
    }.items():
        sheet.column_dimensions[column_letter].width = width

    for column_index in range(start_date_column, end_date_column + 1):
        sheet.column_dimensions[get_column_letter(column_index)].width = 14

    sheet.column_dimensions[get_column_letter(total_column)].width = 16
    sheet.column_dimensions[get_column_letter(attended_column)].width = 18
    sheet.column_dimensions[get_column_letter(percentage_column)].width = 22

    sheet.freeze_panes = "A2"
    sheet.sheet_view.showGridLines = True
    sheet.auto_filter.ref = f"A1:{get_column_letter(percentage_column)}201"
    sheet.page_setup.orientation = "landscape"
    sheet.page_margins.left = 0.25
    sheet.page_margins.right = 0.25
    sheet.page_margins.top = 0.5
    sheet.page_margins.bottom = 0.5

    percentage_range = f"{get_column_letter(percentage_column)}2:{get_column_letter(percentage_column)}201"
    sheet.conditional_formatting.add(
        percentage_range,
        CellIsRule(operator="greaterThan", formula=["0.75"], fill=PatternFill(fill_type="solid", fgColor="C6EFCE")),
    )
    sheet.conditional_formatting.add(
        percentage_range,
        CellIsRule(
            operator="between",
            formula=["0.5", "0.75"],
            fill=PatternFill(fill_type="solid", fgColor="FFEB9C"),
        ),
    )
    sheet.conditional_formatting.add(
        percentage_range,
        CellIsRule(operator="lessThan", formula=["0.5"], fill=PatternFill(fill_type="solid", fgColor="FFC7CE")),
    )

    help_sheet = workbook.create_sheet("Instructions")
    help_sheet["A1"] = "Attendance Template Guide"
    help_sheet["A1"].font = Font(size=14, bold=True)
    help_sheet["A3"] = "1. Keep Roll No, Student Name, and E-mail ID in columns A to C."
    help_sheet["A4"] = "2. Add every new attendance date before Total Classes."
    help_sheet["A5"] = "3. Enter only P or A in date columns."
    help_sheet["A6"] = "4. Total Classes, Attended Classes, and Attendance Percentage update automatically."
    help_sheet["A7"] = "5. Save the file in Excel after adding new date columns so formulas refresh."
    help_sheet.column_dimensions["A"].width = 95

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


# Create required folders and database tables when the app starts.
with app.app_context():
    os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
    db.create_all()


@app.route("/")
def index():
    # Send logged-in users to home, otherwise to login.
    if current_user.is_authenticated:
        return redirect(url_for("home"))
    return redirect(url_for("login"))


@app.route("/register", methods=["GET", "POST"])
def register():
    # If the user is already logged in, no need to show registration again.
    if current_user.is_authenticated:
        return redirect(url_for("home"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not username or not email or not password:
            flash("Please fill in all fields.", "error")
            return render_template("register.html")

        # Check whether the username or email already exists.
        existing_user = User.query.filter(
            (User.username == username) | (User.email == email)
        ).first()

        if existing_user:
            flash("Username or email already exists.", "error")
            return render_template("register.html")

        # Hash the password before storing it in the database.
        hashed_password = generate_password_hash(password)

        new_user = User(
            username=username,
            email=email,
            password=hashed_password,
            role="admin",
        )

        db.session.add(new_user)
        db.session.commit()

        flash("Admin account created successfully. Please log in.", "success")
        return redirect(url_for("login"))

    return render_template("register.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    # If already logged in, go to the protected page.
    if current_user.is_authenticated:
        return redirect(url_for("home"))

    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        user = User.query.filter_by(email=email).first()

        # Check that the user exists, is an admin, and the password matches.
        if user and user.role == "admin" and check_password_hash(user.password, password):
            login_user(user)
            flash("Login successful.", "success")
            return redirect(url_for("home"))

        flash("Invalid email or password.", "error")

    return render_template("login.html")


@app.route("/upload", methods=["POST"])
@login_required
def upload():
    if current_user.role != "admin":
        flash("Access denied.", "error")
        return redirect(url_for("login"))

    uploaded_file = request.files.get("attendance_file")

    if not uploaded_file or uploaded_file.filename == "":
        flash("Please choose an Excel file to upload.", "error")
        return redirect(url_for("home"))

    if not uploaded_file.filename.lower().endswith(".xlsx"):
        flash("Only .xlsx Excel files are supported in this demo.", "error")
        return redirect(url_for("home"))

    safe_name = secure_filename(uploaded_file.filename)
    unique_name = f"{uuid4().hex}_{safe_name}"
    file_path = os.path.join(app.config["UPLOAD_FOLDER"], unique_name)
    uploaded_file.save(file_path)

    try:
        dashboard_data = parse_attendance_sheet(file_path)
    except ValueError as error:
        if os.path.exists(file_path):
            os.remove(file_path)
        flash(str(error), "error")
        return redirect(url_for("home"))

    session["dashboard_data"] = dashboard_data

    summary = dashboard_data["summary"]
    record = UploadRecord(
        filename=safe_name,
        total_students=summary["total_students"],
        present_today=summary["present_today"],
        low_attendance_students=summary["low_attendance_students"],
        average_attendance=summary["average_attendance"],
    )
    db.session.add(record)
    db.session.commit()

    try:
        sent_count = send_attendance_alerts(dashboard_data["students"])
        if sent_count:
            flash(f"Email alerts sent to {sent_count} students below 75% attendance.", "success")
    except Exception:
        db.session.rollback()
        flash("Attendance saved, but email alerts could not be sent. Check mail environment settings.", "error")

    flash("Excel file uploaded and attendance calculated successfully.", "success")
    return redirect(url_for("home"))


@app.route("/download-template")
@login_required
def download_template():
    if current_user.role != "admin":
        flash("Access denied.", "error")
        return redirect(url_for("login"))

    template_file = build_attendance_template()
    return send_file(
        template_file,
        as_attachment=True,
        download_name="attendance_template.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/send-alerts", methods=["POST"])
@login_required
def send_alerts():
    if current_user.role != "admin":
        flash("Access denied.", "error")
        return redirect(url_for("login"))

    dashboard_data = get_dashboard_data()
    alert_students = [
        student for student in dashboard_data["students"] if student["attendance_percentage"] < 75
    ]

    if not alert_students:
        flash("No students with warning or alert status found. No email needed.", "success")
        return redirect(url_for("home"))

    try:
        sent_count = send_attendance_alerts(alert_students)
        if sent_count:
            flash(f"Email alerts sent to {sent_count} students below 75% attendance.", "success")
        else:
            flash("No warning emails were sent because the students below 75% have no email IDs.", "error")
    except Exception:
        db.session.rollback()
        flash("Could not send email alerts. Check mail environment settings.", "error")
    return redirect(url_for("home"))


@app.route("/logout")
@login_required
def logout():
    logout_user()
    flash("You have been logged out.", "success")
    return redirect(url_for("login"))


@app.route("/home")
@login_required
def home():
    # Extra safety check: this app is admin-only.
    if current_user.role != "admin":
        logout_user()
        flash("Access denied.", "error")
        return redirect(url_for("login"))

    dashboard_data = get_dashboard_data()
    reports = build_reports_context(dashboard_data)

    return render_template(
        "home.html",
        summary=dashboard_data["summary"],
        students=dashboard_data["students"],
        reports=reports,
        admin_name=current_user.username,
        now=datetime.now(),
    )


if __name__ == "__main__":
    app.run(debug=True)
