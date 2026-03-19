from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file
from openpyxl import Workbook, load_workbook
from datetime import datetime
import os
import uuid

app = Flask(__name__)
app.secret_key = "hackathon_secret_key_2026"

DATA_DIR = "data"
EXCEL_FILE = os.path.join(DATA_DIR, "registrations.xlsx")

ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = "admin123"


def ensure_excel_file():
    os.makedirs(DATA_DIR, exist_ok=True)

    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Registrations"
        ws.append([
            "Registration ID",
            "Submitted At",
            "Team Name",
            "Team Size",
            "Hackathon Category",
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
            "Payment Status",
            "Approval Status",
            "Remarks"
        ])
        wb.save(EXCEL_FILE)


def calculate_fee(team_size):
    if team_size == 2:
        return 600
    elif team_size == 3:
        return 750
    elif team_size == 4:
        return 900
    return 600


def get_all_registrations():
    ensure_excel_file()
    wb = load_workbook(EXCEL_FILE)
    ws = wb["Registrations"]

    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if any(row):
            records.append({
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
                "year": row[10],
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
                "payment_status": row[23],
                "approval_status": row[24],
                "remarks": row[25]
            })
    return records


def get_dashboard_stats(records):
    total = len(records)
    approved = sum(1 for r in records if r["approval_status"] == "Approved")
    rejected = sum(1 for r in records if r["approval_status"] == "Rejected")
    pending = sum(1 for r in records if r["approval_status"] == "Pending")
    verified = sum(1 for r in records if r["payment_status"] == "Verified")
    payment_pending = sum(1 for r in records if r["payment_status"] == "Pending")
    total_amount = sum(int(r["amount_paid"]) for r in records if str(r["amount_paid"]).isdigit())

    return {
        "total": total,
        "approved": approved,
        "rejected": rejected,
        "pending": pending,
        "verified": verified,
        "payment_pending": payment_pending,
        "total_amount": total_amount
    }


def update_registration_status(registration_id, payment_status=None, approval_status=None, remarks=None):
    ensure_excel_file()
    wb = load_workbook(EXCEL_FILE)
    ws = wb["Registrations"]

    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == registration_id:
            if payment_status is not None:
                ws.cell(row=row, column=24).value = payment_status
            if approval_status is not None:
                ws.cell(row=row, column=25).value = approval_status
            if remarks is not None:
                ws.cell(row=row, column=26).value = remarks
            break

    wb.save(EXCEL_FILE)


@app.route("/")
def home():
    return render_template("home.html")


@app.route("/registration", methods=["GET", "POST"])
def registration():
    if request.method == "POST":
        ensure_excel_file()

        team_name = request.form.get("team_name", "").strip()
        team_size = int(request.form.get("team_size", "2"))
        category = request.form.get("category", "").strip()

        leader_name = request.form.get("leader_name", "").strip()
        leader_email = request.form.get("leader_email", "").strip()
        leader_phone = request.form.get("leader_phone", "").strip()
        college = request.form.get("college", "").strip()
        department = request.form.get("department", "").strip()
        year = request.form.get("year", "").strip()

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

        if not team_name or not leader_name or not leader_email or not leader_phone or not college or not department or not year or not member2_name or not member2_email or not member2_phone or not transaction_id or not amount_paid:
            flash("Please fill all mandatory fields.")
            return redirect(url_for("registration"))

        expected_fee = calculate_fee(team_size)

        try:
            amount_paid_int = int(amount_paid)
        except ValueError:
            flash("Amount paid must be a valid number.")
            return redirect(url_for("registration"))

        if amount_paid_int != expected_fee:
            flash(f"Incorrect fee. For team size {team_size}, fee must be ₹{expected_fee}.")
            return redirect(url_for("registration"))

        if team_size == 3 and not member3_name:
            flash("Member 3 details are required for team size 3.")
            return redirect(url_for("registration"))

        if team_size == 4 and (not member3_name or not member4_name):
            flash("Member 3 and Member 4 details are required for team size 4.")
            return redirect(url_for("registration"))

        reg_id = "HV" + datetime.now().strftime("%Y%m%d") + str(uuid.uuid4().hex[:5]).upper()
        submitted_at = datetime.now().strftime("%d-%m-%Y %H:%M:%S")

        wb = load_workbook(EXCEL_FILE)
        ws = wb["Registrations"]

        ws.append([
            reg_id,
            submitted_at,
            team_name,
            team_size,
            category,
            leader_name,
            leader_email,
            leader_phone,
            college,
            department,
            year,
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
            "Pending",
            "Pending",
            ""
        ])
        wb.save(EXCEL_FILE)

        return render_template("success.html", reg_id=reg_id, team_name=team_name)

    return render_template("registration.html")


@app.route("/admin", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session["admin_logged_in"] = True
            return redirect(url_for("admin_dashboard"))
        else:
            flash("Invalid admin credentials.")
            return redirect(url_for("admin_login"))

    return render_template("admin_login.html")


@app.route("/admin/dashboard")
def admin_dashboard():
    if not session.get("admin_logged_in"):
        flash("Please login as admin.")
        return redirect(url_for("admin_login"))

    records = get_all_registrations()
    stats = get_dashboard_stats(records)
    return render_template("admin_dashboard.html", records=records, stats=stats)


@app.route("/admin/view/<registration_id>")
def view_registration(registration_id):
    if not session.get("admin_logged_in"):
        flash("Please login as admin.")
        return redirect(url_for("admin_login"))

    records = get_all_registrations()
    selected = None
    for record in records:
        if record["registration_id"] == registration_id:
            selected = record
            break

    if not selected:
        flash("Registration not found.")
        return redirect(url_for("admin_dashboard"))

    return render_template("view_registration.html", record=selected)


@app.route("/admin/approve/<registration_id>")
def approve_registration(registration_id):
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin_login"))

    update_registration_status(registration_id, payment_status="Verified", approval_status="Approved", remarks="Approved by admin")
    flash("Registration approved successfully.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/reject/<registration_id>")
def reject_registration(registration_id):
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin_login"))

    update_registration_status(registration_id, payment_status="Rejected", approval_status="Rejected", remarks="Rejected by admin")
    flash("Registration rejected successfully.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/download")
def download_excel():
    if not session.get("admin_logged_in"):
        flash("Please login as admin.")
        return redirect(url_for("admin_login"))

    ensure_excel_file()
    return send_file(EXCEL_FILE, as_attachment=True, download_name="hackathon_registrations.xlsx")


@app.route("/logout")
def logout():
    session.pop("admin_logged_in", None)
    flash("Logged out successfully.")
    return redirect(url_for("home"))


if __name__ == "__main__":
    ensure_excel_file()
    app.run(host="0.0.0.0", port=5000, debug=True)
