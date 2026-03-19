from flask import Flask, render_template, request, redirect, url_for, send_file, session, flash
from openpyxl import Workbook, load_workbook
from datetime import datetime
import os

app = Flask(__name__)
app.secret_key = "your_secret_key_here"

# Excel file path
DATA_FOLDER = "data"
EXCEL_FILE = os.path.join(DATA_FOLDER, "registrations.xlsx")

# Simple admin login credentials
ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = "admin123"


def create_excel_if_not_exists():
    os.makedirs(DATA_FOLDER, exist_ok=True)

    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Registrations"
        ws.append([
            "S.No",
            "Date & Time",
            "Full Name",
            "Email",
            "Phone Number",
            "College Name",
            "Department",
            "Team Name",
            "Transaction ID"
        ])
        wb.save(EXCEL_FILE)


def get_next_serial_number(ws):
    return ws.max_row  # header is row 1, so next row serial starts from 1 automatically


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/submit", methods=["POST"])
def submit():
    create_excel_if_not_exists()

    full_name = request.form.get("full_name", "").strip()
    email = request.form.get("email", "").strip()
    phone = request.form.get("phone", "").strip()
    college = request.form.get("college", "").strip()
    department = request.form.get("department", "").strip()
    team_name = request.form.get("team_name", "").strip()
    transaction_id = request.form.get("transaction_id", "").strip()

    # Basic validation
    if not all([full_name, email, phone, college, department, team_name, transaction_id]):
        flash("All fields are required.")
        return redirect(url_for("home"))

    wb = load_workbook(EXCEL_FILE)
    ws = wb["Registrations"]

    serial_no = get_next_serial_number(ws)
    current_time = datetime.now().strftime("%d-%m-%Y %H:%M:%S")

    ws.append([
        serial_no,
        current_time,
        full_name,
        email,
        phone,
        college,
        department,
        team_name,
        transaction_id
    ])

    wb.save(EXCEL_FILE)

    return render_template("success.html", name=full_name)


@app.route("/admin", methods=["GET", "POST"])
def admin():
    if request.method == "POST":
        username = request.form.get("username", "")
        password = request.form.get("password", "")

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session["admin_logged_in"] = True
            return redirect(url_for("download_excel"))
        else:
            flash("Invalid admin username or password.")
            return redirect(url_for("admin"))

    return render_template("admin_login.html")


@app.route("/download")
def download_excel():
    if not session.get("admin_logged_in"):
        flash("Please login as admin first.")
        return redirect(url_for("admin"))

    create_excel_if_not_exists()

    return send_file(
        EXCEL_FILE,
        as_attachment=True,
        download_name="registrations.xlsx"
    )


@app.route("/logout")
def logout():
    session.pop("admin_logged_in", None)
    flash("Logged out successfully.")
    return redirect(url_for("home"))


if __name__ == "__main__":
    create_excel_if_not_exists()
    app.run(host="0.0.0.0", port=5000, debug=True)
