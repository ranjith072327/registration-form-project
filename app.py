import os
import uuid
from datetime import datetime
from flask import (
    Flask, render_template, request, redirect,
    url_for, flash, session, send_file, send_from_directory
)
from werkzeug.utils import secure_filename
from openpyxl import Workbook, load_workbook

app = Flask(__name__)
app.secret_key = "premium_excel_hackverse_2026"

BASE_DIR = os.path.abspath(os.path.dirname(__file__))

DATA_DIR = os.path.join(BASE_DIR, "data")
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
PAYMENT_DIR = os.path.join(UPLOAD_DIR, "payments")
GALLERY_DIR = os.path.join(UPLOAD_DIR, "gallery")
LOGO_DIR = os.path.join(UPLOAD_DIR, "logos")

EXCEL_FILE = os.path.join(DATA_DIR, "hackverse_data.xlsx")

ALLOWED_IMAGE_EXTENSIONS = {"png", "jpg", "jpeg", "webp"}

ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = "admin123"


# -----------------------------
# Basic setup
# -----------------------------
def ensure_directories():
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    os.makedirs(PAYMENT_DIR, exist_ok=True)
    os.makedirs(GALLERY_DIR, exist_ok=True)
    os.makedirs(LOGO_DIR, exist_ok=True)


def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_IMAGE_EXTENSIONS


def calculate_fee(team_size):
    team_size = int(team_size)
    if team_size == 2:
        return 600
    if team_size == 3:
        return 750
    if team_size == 4:
        return 900
    return 600


def load_workbook_safe():
    ensure_directories()
    if not os.path.exists(EXCEL_FILE):
        create_excel_file()
    return load_workbook(EXCEL_FILE)


def save_workbook_safe(wb):
    wb.save(EXCEL_FILE)


# -----------------------------
# Excel initialization
# -----------------------------
def create_excel_file():
    wb = Workbook()

    # Registrations
    ws1 = wb.active
    ws1.title = "Registrations"
    ws1.append([
        "Registration ID",
        "Submitted At",
        "Team Name",
        "Team Size",
        "Category",
        "Leader Name",
        "Leader Email",
        "Leader Phone",
        "College",
        "Department",
        "Year of Study",
        "Member 2 Name",
        "Member 2 Email",
        "Member 2 Phone",
        "Member 3 Name",
        "Member 3 Email",
        "Member 3 Phone",
        "Member 4 Name",
        "Member 4 Email",
        "Member 4 Phone",
        "Amount Paid",
        "Expected Fee",
        "Transaction ID",
        "Payment Screenshot",
        "Payment Mode",
        "Payment Status",
        "Approval Status",
        "Remarks"
    ])

    # CustomQuestions
    ws2 = wb.create_sheet("CustomQuestions")
    ws2.append([
        "Question ID",
        "Question Label",
        "Field Name",
        "Field Type",
        "Required",
        "Options",
        "Active",
        "Display Order"
    ])
    ws2.append([1, "Project Idea Title", "project_idea_title", "text", "Yes", "", "Yes", 1])
    ws2.append([2, "GitHub Profile Link", "github_profile", "text", "No", "", "Yes", 2])
    ws2.append([3, "Preferred AI Tool", "preferred_ai_tool", "select", "No", "ChatGPT,Ollama,GitHub Copilot,Claude,Other", "Yes", 3])
    ws2.append([4, "Idea Summary", "idea_summary", "textarea", "Yes", "", "Yes", 4])

    # CustomAnswers
    ws3 = wb.create_sheet("CustomAnswers")
    ws3.append([
        "Registration ID",
        "Field Name",
        "Answer"
    ])

    # Gallery
    ws4 = wb.create_sheet("Gallery")
    ws4.append([
        "Image ID",
        "Title",
        "Image Path",
        "Uploaded At"
    ])

    # Settings
    ws5 = wb.create_sheet("Settings")
    ws5.append(["Setting Key", "Setting Value"])
    default_settings = [
        ("college_name", "VIGNAN'S INSTITUTE OF MANAGEMENT AND TECHNOLOGY FOR WOMEN"),
        ("college_subtitle", "An Autonomous Institution, Approved by AICTE and Affiliated to JNTUH"),
        ("college_address", "Kondapur (V), Hyderabad, Medchal Dist - 501301"),
        ("hackathon_title", "24-Hour HACKVERSE 1.0"),
        ("hackathon_subtitle", "Coding with AI Tools | Build • Innovate • Solve using AI"),
        ("college_logo", ""),
        ("partner_logo", ""),
        ("contact_email", "hackverse@vmtw.in"),
        ("contact_phone", "+91-XXXXXXXXXX"),
        ("faculty_coordinator", "Dr. C. Srinivasa Kumar"),
        ("student_coordinator_1", "Student Coordinator 1"),
        ("student_coordinator_2", "Student Coordinator 2")
    ]
    for row in default_settings:
        ws5.append(row)

    wb.save(EXCEL_FILE)


# -----------------------------
# Settings helpers
# -----------------------------
def get_all_settings():
    wb = load_workbook_safe()
    ws = wb["Settings"]
    settings = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            settings[str(row[0])] = "" if row[1] is None else str(row[1])

    return settings


def get_setting(key, default=""):
    settings = get_all_settings()
    return settings.get(key, default)


def update_setting(key, value):
    wb = load_workbook_safe()
    ws = wb["Settings"]

    found = False
    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == key:
            ws.cell(row=row, column=2).value = value
            found = True
            break

    if not found:
        ws.append([key, value])

    save_workbook_safe(wb)


# -----------------------------
# Custom questions helpers
# -----------------------------
def get_all_custom_questions():
    wb = load_workbook_safe()
    ws = wb["CustomQuestions"]
    questions = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            questions.append({
                "question_id": row[0],
                "question_label": row[1],
                "field_name": row[2],
                "field_type": row[3],
                "required": row[4],
                "options": row[5] if row[5] else "",
                "active": row[6],
                "display_order": row[7] if row[7] is not None else 0
            })

    questions.sort(key=lambda x: x["display_order"])
    return questions


def get_active_custom_questions():
    return [q for q in get_all_custom_questions() if str(q["active"]).lower() == "yes"]


def add_custom_question(question_label, field_name, field_type, required, options, display_order):
    wb = load_workbook_safe()
    ws = wb["CustomQuestions"]

    # unique field name check
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[2] == field_name:
            return False, "Field name already exists."

    next_id = 1
    if ws.max_row >= 2:
        existing_ids = [ws.cell(row=i, column=1).value for i in range(2, ws.max_row + 1) if ws.cell(row=i, column=1).value]
        if existing_ids:
            next_id = max(existing_ids) + 1

    ws.append([
        next_id,
        question_label,
        field_name,
        field_type,
        required,
        options,
        "Yes",
        display_order
    ])
    save_workbook_safe(wb)
    return True, "Question added successfully."


def toggle_custom_question(question_id):
    wb = load_workbook_safe()
    ws = wb["CustomQuestions"]

    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == question_id:
            current = str(ws.cell(row=row, column=7).value).lower()
            ws.cell(row=row, column=7).value = "No" if current == "yes" else "Yes"
            break

    save_workbook_safe(wb)


def delete_custom_question(question_id):
    wb = load_workbook_safe()
    ws = wb["CustomQuestions"]

    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == question_id:
            ws.delete_rows(row, 1)
            break

    save_workbook_safe(wb)


# -----------------------------
# Registration helpers
# -----------------------------
def generate_registration_id():
    return "HV" + datetime.now().strftime("%Y%m%d") + uuid.uuid4().hex[:5].upper()


def save_registration(data):
    wb = load_workbook_safe()
    ws = wb["Registrations"]
    ws.append(data)
    save_workbook_safe(wb)


def save_custom_answers(registration_id, form_data):
    wb = load_workbook_safe()
    ws = wb["CustomAnswers"]
    questions = get_active_custom_questions()

    for q in questions:
        answer = form_data.get(q["field_name"], "").strip()
        ws.append([registration_id, q["field_name"], answer])

    save_workbook_safe(wb)


def get_all_registrations():
    wb = load_workbook_safe()
    ws = wb["Registrations"]
    rows = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            rows.append({
                "registration_id": row[0],
                "submitted_at": row[1],
                "team_name": row[2],
                "team_size": row[3],
                "category": row[4],
                "leader_name": row[5],
                "leader_email": row[6],
                "leader_phone": row[7],
                "college": row[8],
                "department": row[9],
                "year_of_study": row[10],
                "member2_name": row[11],
                "member2_email": row[12],
                "member2_phone": row[13],
                "member3_name": row[14],
                "member3_email": row[15],
                "member3_phone": row[16],
                "member4_name": row[17],
                "member4_email": row[18],
                "member4_phone": row[19],
                "amount_paid": row[20],
                "expected_fee": row[21],
                "transaction_id": row[22],
                "payment_screenshot": row[23],
                "payment_mode": row[24],
                "payment_status": row[25],
                "approval_status": row[26],
                "remarks": row[27]
            })

    rows.reverse()
    return rows


def get_registration_by_id(registration_id):
    registrations = get_all_registrations()
    for row in registrations:
        if row["registration_id"] == registration_id:
            return row
    return None


def get_custom_answers_for_registration(registration_id):
    wb = load_workbook_safe()
    ws = wb["CustomAnswers"]
    answers = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == registration_id:
            answers[row[1]] = row[2]

    return answers


def update_registration_status(registration_id, payment_status=None, approval_status=None, remarks=None):
    wb = load_workbook_safe()
    ws = wb["Registrations"]

    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == registration_id:
            if payment_status is not None:
                ws.cell(row=row, column=26).value = payment_status
            if approval_status is not None:
                ws.cell(row=row, column=27).value = approval_status
            if remarks is not None:
                ws.cell(row=row, column=28).value = remarks
            break

    save_workbook_safe(wb)


def get_dashboard_stats():
    registrations = get_all_registrations()

    total = len(registrations)
    approved = sum(1 for r in registrations if str(r["approval_status"]).lower() == "approved")
    rejected = sum(1 for r in registrations if str(r["approval_status"]).lower() == "rejected")
    pending = sum(1 for r in registrations if str(r["approval_status"]).lower() == "pending")
    verified = sum(1 for r in registrations if str(r["payment_status"]).lower() == "verified")
    payment_pending = sum(1 for r in registrations if str(r["payment_status"]).lower() == "pending")

    total_amount = 0
    for r in registrations:
        try:
            total_amount += int(r["amount_paid"])
        except Exception:
            pass

    return {
        "total": total,
        "approved": approved,
        "rejected": rejected,
        "pending": pending,
        "verified": verified,
        "payment_pending": payment_pending,
        "total_amount": total_amount
    }


# -----------------------------
# Gallery helpers
# -----------------------------
def get_all_gallery_items():
    wb = load_workbook_safe()
    ws = wb["Gallery"]
    items = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            items.append({
                "image_id": row[0],
                "title": row[1],
                "image_path": row[2],
                "uploaded_at": row[3]
            })

    items.reverse()
    return items


def add_gallery_item(title, image_path):
    wb = load_workbook_safe()
    ws = wb["Gallery"]

    next_id = 1
    if ws.max_row >= 2:
        existing_ids = [ws.cell(row=i, column=1).value for i in range(2, ws.max_row + 1) if ws.cell(row=i, column=1).value]
        if existing_ids:
            next_id = max(existing_ids) + 1

    ws.append([
        next_id,
        title,
        image_path,
        datetime.now().strftime("%d-%m-%Y %H:%M:%S")
    ])
    save_workbook_safe(wb)


def delete_gallery_item(image_id):
    wb = load_workbook_safe()
    ws = wb["Gallery"]

    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == image_id:
            ws.delete_rows(row, 1)
            break

    save_workbook_safe(wb)


# -----------------------------
# File saving helpers
# -----------------------------
def save_uploaded_image(file_storage, folder_path, prefix):
    if not file_storage or file_storage.filename == "":
        return ""

    if not allowed_file(file_storage.filename):
        return ""

    ext = file_storage.filename.rsplit(".", 1)[1].lower()
    filename = secure_filename(f"{prefix}_{uuid.uuid4().hex}.{ext}")
    filepath = os.path.join(folder_path, filename)
    file_storage.save(filepath)

    relative_folder = os.path.basename(folder_path)
    return f"{relative_folder}/{filename}"


# -----------------------------
# Context processor
# -----------------------------
@app.context_processor
def inject_site_settings():
    return {"site_settings": get_all_settings()}


# -----------------------------
# Routes - public
# -----------------------------
@app.route("/")
def home():
    gallery_items = get_all_gallery_items()[:8]
    return render_template("home.html", gallery_items=gallery_items)


@app.route("/registration", methods=["GET", "POST"])
def registration():
    custom_questions = get_active_custom_questions()

    if request.method == "POST":
        team_name = request.form.get("team_name", "").strip()
        team_size = request.form.get("team_size", "2").strip()
        category = request.form.get("category", "").strip()

        leader_name = request.form.get("leader_name", "").strip()
        leader_email = request.form.get("leader_email", "").strip()
        leader_phone = request.form.get("leader_phone", "").strip()
        college = request.form.get("college", "").strip()
        department = request.form.get("department", "").strip()
        year_of_study = request.form.get("year_of_study", "").strip()

        member2_name = request.form.get("member2_name", "").strip()
        member2_email = request.form.get("member2_email", "").strip()
        member2_phone = request.form.get("member2_phone", "").strip()

        member3_name = request.form.get("member3_name", "").strip()
        member3_email = request.form.get("member3_email", "").strip()
        member3_phone = request.form.get("member3_phone", "").strip()

        member4_name = request.form.get("member4_name", "").strip()
        member4_email = request.form.get("member4_email", "").strip()
        member4_phone = request.form.get("member4_phone", "").strip()

        amount_paid = request.form.get("amount_paid", "").strip()
        transaction_id = request.form.get("transaction_id", "").strip()
        payment_mode = request.form.get("payment_mode", "").strip()
        declaration = request.form.get("declaration", "").strip()

        if not all([
            team_name, team_size, category,
            leader_name, leader_email, leader_phone,
            college, department, year_of_study,
            member2_name, member2_email, member2_phone,
            amount_paid, transaction_id, payment_mode, declaration
        ]):
            flash("Please fill all mandatory fields.")
            return render_template("registration.html", custom_questions=custom_questions)

        try:
            team_size_int = int(team_size)
            amount_paid_int = int(amount_paid)
        except ValueError:
            flash("Team size and amount paid must be valid numbers.")
            return render_template("registration.html", custom_questions=custom_questions)

        expected_fee = calculate_fee(team_size_int)

        if amount_paid_int != expected_fee:
            flash(f"Incorrect fee. For team size {team_size_int}, fee must be ₹{expected_fee}.")
            return render_template("registration.html", custom_questions=custom_questions)

        if team_size_int == 3 and not member3_name:
            flash("Member 3 details are required for 3-member team.")
            return render_template("registration.html", custom_questions=custom_questions)

        if team_size_int == 4 and (not member3_name or not member4_name):
            flash("Member 3 and Member 4 details are required for 4-member team.")
            return render_template("registration.html", custom_questions=custom_questions)

        # Validate required custom questions
        for q in custom_questions:
            if str(q["required"]).lower() == "yes":
                answer = request.form.get(q["field_name"], "").strip()
                if not answer:
                    flash(f"{q['question_label']} is required.")
                    return render_template("registration.html", custom_questions=custom_questions)

        payment_file = request.files.get("payment_screenshot")
        payment_screenshot_path = save_uploaded_image(payment_file, PAYMENT_DIR, "payment")

        if not payment_screenshot_path:
            flash("Please upload a valid payment screenshot image.")
            return render_template("registration.html", custom_questions=custom_questions)

        registration_id = generate_registration_id()
        submitted_at = datetime.now().strftime("%d-%m-%Y %H:%M:%S")

        save_registration([
            registration_id,
            submitted_at,
            team_name,
            team_size_int,
            category,
            leader_name,
            leader_email,
            leader_phone,
            college,
            department,
            year_of_study,
            member2_name,
            member2_email,
            member2_phone,
            member3_name,
            member3_email,
            member3_phone,
            member4_name,
            member4_email,
            member4_phone,
            amount_paid_int,
            expected_fee,
            transaction_id,
            payment_screenshot_path,
            payment_mode,
            "Pending",
            "Pending",
            ""
        ])

        save_custom_answers(registration_id, request.form)

        return render_template(
            "success.html",
            registration_id=registration_id,
            team_name=team_name
        )

    return render_template("registration.html", custom_questions=custom_questions)


# -----------------------------
# Routes - admin auth
# -----------------------------
@app.route("/admin", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session["admin_logged_in"] = True
            return redirect(url_for("admin_dashboard"))

        flash("Invalid admin username or password.")
        return redirect(url_for("admin_login"))

    return render_template("admin_login.html")


@app.route("/logout")
def logout():
    session.pop("admin_logged_in", None)
    flash("Logged out successfully.")
    return redirect(url_for("home"))


def admin_required():
    if not session.get("admin_logged_in"):
        flash("Please login as admin.")
        return False
    return True


# -----------------------------
# Routes - admin dashboard
# -----------------------------
@app.route("/admin/dashboard")
def admin_dashboard():
    if not admin_required():
        return redirect(url_for("admin_login"))

    stats = get_dashboard_stats()
    registrations = get_all_registrations()
    return render_template("admin_dashboard.html", stats=stats, registrations=registrations)


@app.route("/admin/registration/<registration_id>")
def admin_view_registration(registration_id):
    if not admin_required():
        return redirect(url_for("admin_login"))

    registration = get_registration_by_id(registration_id)
    if not registration:
        flash("Registration not found.")
        return redirect(url_for("admin_dashboard"))

    custom_answers = get_custom_answers_for_registration(registration_id)
    questions = get_all_custom_questions()

    return render_template(
        "view_registration.html",
        registration=registration,
        custom_answers=custom_answers,
        questions=questions
    )


@app.route("/admin/approve/<registration_id>")
def admin_approve(registration_id):
    if not admin_required():
        return redirect(url_for("admin_login"))

    update_registration_status(
        registration_id,
        payment_status="Verified",
        approval_status="Approved",
        remarks="Approved by admin"
    )
    flash("Registration approved successfully.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/reject/<registration_id>")
def admin_reject(registration_id):
    if not admin_required():
        return redirect(url_for("admin_login"))

    update_registration_status(
        registration_id,
        payment_status="Rejected",
        approval_status="Rejected",
        remarks="Rejected by admin"
    )
    flash("Registration rejected successfully.")
    return redirect(url_for("admin_dashboard"))


# -----------------------------
# Routes - admin questions
# -----------------------------
@app.route("/admin/questions", methods=["GET", "POST"])
def admin_questions():
    if not admin_required():
        return redirect(url_for("admin_login"))

    if request.method == "POST":
        question_label = request.form.get("question_label", "").strip()
        field_name = request.form.get("field_name", "").strip()
        field_type = request.form.get("field_type", "").strip()
        required = "Yes" if request.form.get("is_required") == "on" else "No"
        options = request.form.get("options", "").strip()

        try:
            display_order = int(request.form.get("display_order", "0").strip())
        except ValueError:
            display_order = 0

        if not question_label or not field_name or not field_type:
            flash("Please fill all required question fields.")
            return redirect(url_for("admin_questions"))

        ok, msg = add_custom_question(
            question_label, field_name, field_type,
            required, options, display_order
        )
        flash(msg)
        return redirect(url_for("admin_questions"))

    questions = get_all_custom_questions()
    return render_template("admin_questions.html", questions=questions)


@app.route("/admin/questions/toggle/<int:question_id>")
def admin_toggle_question(question_id):
    if not admin_required():
        return redirect(url_for("admin_login"))

    toggle_custom_question(question_id)
    flash("Question status updated.")
    return redirect(url_for("admin_questions"))


@app.route("/admin/questions/delete/<int:question_id>")
def admin_delete_question(question_id):
    if not admin_required():
        return redirect(url_for("admin_login"))

    delete_custom_question(question_id)
    flash("Question deleted.")
    return redirect(url_for("admin_questions"))


# -----------------------------
# Routes - admin gallery
# -----------------------------
@app.route("/admin/gallery", methods=["GET", "POST"])
def admin_gallery():
    if not admin_required():
        return redirect(url_for("admin_login"))

    if request.method == "POST":
        title = request.form.get("title", "").strip()
        image_file = request.files.get("gallery_image")

        image_path = save_uploaded_image(image_file, GALLERY_DIR, "gallery")
        if not image_path:
            flash("Please upload a valid gallery image.")
            return redirect(url_for("admin_gallery"))

        add_gallery_item(title, image_path)
        flash("Gallery image added successfully.")
        return redirect(url_for("admin_gallery"))

    gallery_items = get_all_gallery_items()
    return render_template("admin_gallery.html", gallery_items=gallery_items)


@app.route("/admin/gallery/delete/<int:image_id>")
def admin_gallery_delete(image_id):
    if not admin_required():
        return redirect(url_for("admin_login"))

    delete_gallery_item(image_id)
    flash("Gallery item deleted.")
    return redirect(url_for("admin_gallery"))


# -----------------------------
# Routes - admin settings
# -----------------------------
@app.route("/admin/settings", methods=["GET", "POST"])
def admin_settings():
    if not admin_required():
        return redirect(url_for("admin_login"))

    if request.method == "POST":
        text_fields = [
            "college_name",
            "college_subtitle",
            "college_address",
            "hackathon_title",
            "hackathon_subtitle",
            "contact_email",
            "contact_phone",
            "faculty_coordinator",
            "student_coordinator_1",
            "student_coordinator_2"
        ]

        for field in text_fields:
            update_setting(field, request.form.get(field, "").strip())

        college_logo_file = request.files.get("college_logo")
        partner_logo_file = request.files.get("partner_logo")

        college_logo_path = save_uploaded_image(college_logo_file, LOGO_DIR, "college_logo")
        partner_logo_path = save_uploaded_image(partner_logo_file, LOGO_DIR, "partner_logo")

        if college_logo_path:
            update_setting("college_logo", college_logo_path)

        if partner_logo_path:
            update_setting("partner_logo", partner_logo_path)

        flash("Settings updated successfully.")
        return redirect(url_for("admin_settings"))

    settings = get_all_settings()
    return render_template("admin_settings.html", settings=settings)


# -----------------------------
# Routes - export
# -----------------------------
@app.route("/admin/export")
def admin_export():
    if not admin_required():
        return redirect(url_for("admin_login"))

    if os.path.exists(EXCEL_FILE):
        return send_file(EXCEL_FILE, as_attachment=True, download_name="hackverse_data.xlsx")

    flash("Excel file not found.")
    return redirect(url_for("admin_dashboard"))


# -----------------------------
# Uploaded files route
# -----------------------------
@app.route("/uploads/<folder>/<filename>")
def serve_upload(folder, filename):
    folder_map = {
        "payments": PAYMENT_DIR,
        "gallery": GALLERY_DIR,
        "logos": LOGO_DIR
    }

    target_dir = folder_map.get(folder)
    if not target_dir:
        flash("Invalid file path.")
        return redirect(url_for("home"))

    return send_from_directory(target_dir, filename)


# -----------------------------
# App startup
# -----------------------------
ensure_directories()
if not os.path.exists(EXCEL_FILE):
    create_excel_file()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
