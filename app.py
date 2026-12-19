"""
app.py
------
Smart School Directory Website with Dual QR Codes.
Backend: Python Flask + SQLite + pandas/openpyxl + qrcode.
Frontend: Bootstrap 5 + Jinja2 + Vanilla JavaScript (no build step required).

Environment Variables:
- PORT        : Port to listen on (default: 5000)
- ADMIN_PIN   : PIN for /admin page (default: 1234)
- SECRET_KEY  : Flask session signing key (default: generated dev fallback)
- BASE_URL    : Optional public URL override for QR codes (e.g., https://myschool.onrender.com)
"""

from __future__ import annotations

import io
import os
import re
import secrets
from functools import wraps
from pathlib import Path

import qrcode
from flask import (
    Flask,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from werkzeug.middleware.proxy_fix import ProxyFix

from excel_sync import (
    class_sort_key,
    clean_aadhaar,
    get_db_connection,
    init_db,
    mask_aadhaar,
    sync_all_excel_files,
)

# ---------------------------------------------------------------------------
# App Configuration
# ---------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
UPLOADS_DIR = BASE_DIR / "uploads"
DB_PATH = BASE_DIR / "school.db"

ALLOWED_EXTENSIONS = {".xlsx", ".xls"}

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-school-qr-secret-change-in-prod")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB max upload

# Respect X-Forwarded-Proto and X-Forwarded-Host headers when deployed on
# Render / Railway / PythonAnywhere so generated QR codes use the live HTTPS URL.
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1, x_prefix=1)

ADMIN_PIN = os.environ.get("ADMIN_PIN", "1234").strip()
PUBLIC_BASE_URL = os.environ.get("BASE_URL", "").strip().rstrip("/")

UPLOADS_DIR.mkdir(parents=True, exist_ok=True)


def bootstrap_database() -> None:
    """Create SQLite tables and auto-sync from uploads/ if DB has no records yet."""
    init_db(str(DB_PATH))
    conn = get_db_connection(str(DB_PATH))
    try:
        student_count = conn.execute("SELECT COUNT(*) FROM students").fetchone()[0]
        teacher_count = conn.execute("SELECT COUNT(*) FROM teachers").fetchone()[0]
    finally:
        conn.close()

    if student_count == 0 and teacher_count == 0:
        has_excel = any(
            f.suffix.lower() in ALLOWED_EXTENSIONS and not f.name.startswith("~$")
            for f in UPLOADS_DIR.iterdir()
            if f.is_file()
        )
        if has_excel:
            sync_all_excel_files(str(UPLOADS_DIR), str(DB_PATH))


bootstrap_database()


# ---------------------------------------------------------------------------
# Helper Functions
# ---------------------------------------------------------------------------

def get_live_base_url() -> str:
    """Return the public base URL used inside the QR codes."""
    if PUBLIC_BASE_URL:
        return PUBLIC_BASE_URL
    return request.host_url.rstrip("/")


def get_school_info() -> dict:
    """Fetch the single school metadata row from SQLite."""
    conn = get_db_connection(str(DB_PATH))
    try:
        row = conn.execute("SELECT * FROM school_info WHERE id = 1").fetchone()
        return dict(row) if row else {}
    finally:
        conn.close()


def format_aadhaar_for_display(aadhaar: str | None, display_mode: str) -> str:
    """Format Aadhaar as masked or full depending on Admin DB setting."""
    if not aadhaar:
        return "Not provided"
    if display_mode == "full":
        return aadhaar
    return mask_aadhaar(aadhaar)


def safe_excel_filename(original_name: str) -> str:
    """
    Sanitize an uploaded filename to prevent path traversal while keeping
    spaces/letters needed for automatic class inference (e.g. '6  Th Class  A  details.xlsx').
    """
    name = os.path.basename(original_name).strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
    name = re.sub(r"\s+", " ", name).strip()
    if not name or name in {".", ".."}:
        name = "uploaded_file.xlsx"
    return name


def admin_required(view_func):
    """Decorator to protect Admin routes behind the session-authenticated PIN."""
    @wraps(view_func)
    def wrapper(*args, **kwargs):
        if not session.get("is_admin"):
            return redirect(url_for("admin_login"))
        return view_func(*args, **kwargs)
    return wrapper


def build_qr_png_bytes(target_url: str) -> io.BytesIO:
    """Generate a high-contrast, print-ready PNG QR code in memory."""
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_H,
        box_size=10,
        border=3,
    )
    qr.add_data(target_url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="#0f2942", back_color="white")
    buffer = io.BytesIO()
    img.save(buffer, format="PNG")
    buffer.seek(0)
    return buffer


# Make school_info globally accessible in templates (for navbar/footer title)
@app.context_processor
def inject_school_info():
    return {"site_school": get_school_info()}


# ---------------------------------------------------------------------------
# Public Pages
# ---------------------------------------------------------------------------

@app.route("/")
def home():
    """Home page displaying the 2 scannable, printable QR codes."""
    base_url = get_live_base_url()
    school_details_url = f"{base_url}{url_for('school_details')}"
    menu_url = f"{base_url}{url_for('menu')}"

    conn = get_db_connection(str(DB_PATH))
    try:
        student_count = conn.execute("SELECT COUNT(*) FROM students").fetchone()[0]
        teacher_count = conn.execute("SELECT COUNT(*) FROM teachers").fetchone()[0]
        class_count = conn.execute("SELECT COUNT(DISTINCT class_name) FROM students").fetchone()[0]
    finally:
        conn.close()

    return render_template(
        "index.html",
        base_url=base_url,
        school_details_url=school_details_url,
        menu_url=menu_url,
        student_count=student_count,
        teacher_count=teacher_count,
        class_count=class_count,
    )


@app.route("/qr/<qr_type>.png")
def qr_image(qr_type: str):
    """Serve dynamically generated QR code PNGs for School Details or Menu."""
    base_url = get_live_base_url()
    if qr_type == "school-details":
        target_url = f"{base_url}{url_for('school_details')}"
        filename = "QR_1_School_Details.png"
    elif qr_type == "menu":
        target_url = f"{base_url}{url_for('menu')}"
        filename = "QR_2_Interactive_Menu.png"
    else:
        return "Invalid QR code type", 404

    buffer = build_qr_png_bytes(target_url)
    as_download = request.args.get("download") == "1"
    return send_file(
        buffer,
        mimetype="image/png",
        as_attachment=as_download,
        download_name=filename,
    )


@app.route("/school-details")
def school_details():
    """Page 1 (QR Code 1): Public School Profile & Contact Details."""
    info = get_school_info()
    conn = get_db_connection(str(DB_PATH))
    try:
        student_count = conn.execute("SELECT COUNT(*) FROM students").fetchone()[0]
        teacher_count = conn.execute("SELECT COUNT(*) FROM teachers").fetchone()[0]
        class_count = conn.execute("SELECT COUNT(DISTINCT class_name) FROM students").fetchone()[0]
    finally:
        conn.close()

    return render_template(
        "school_details.html",
        info=info,
        student_count=student_count,
        teacher_count=teacher_count,
        class_count=class_count,
    )


@app.route("/menu")
def menu():
    """Page 2 (QR Code 2): Public Interactive Menu with 5 Bootstrap Modals."""
    conn = get_db_connection(str(DB_PATH))
    try:
        rows = conn.execute("SELECT DISTINCT class_name FROM students").fetchall()
        classes = sorted([r["class_name"] for r in rows], key=class_sort_key)
    finally:
        conn.close()

    return render_template("menu.html", classes=classes)


@app.route("/health")
def health():
    """Lightweight health-check endpoint for cloud hosting platforms."""
    return jsonify({"status": "ok"})


# ---------------------------------------------------------------------------
# Public JSON API Endpoints (used by Menu modals via fetch())
# ---------------------------------------------------------------------------

@app.route("/api/classes")
def api_classes():
    """Return sorted list of distinct class names from SQLite."""
    conn = get_db_connection(str(DB_PATH))
    try:
        rows = conn.execute("SELECT DISTINCT class_name FROM students").fetchall()
        classes = sorted([r["class_name"] for r in rows], key=class_sort_key)
        return jsonify({"classes": classes})
    finally:
        conn.close()


@app.route("/api/students/summary")
def api_students_summary():
    """Return total student count and class-wise breakdown."""
    conn = get_db_connection(str(DB_PATH))
    try:
        rows = conn.execute(
            """
            SELECT class_name, COUNT(*) AS count
            FROM students
            GROUP BY class_name
            """
        ).fetchall()
        breakdown = sorted(
            [{"class_name": r["class_name"], "count": r["count"]} for r in rows],
            key=lambda x: class_sort_key(x["class_name"]),
        )
        total = sum(item["count"] for item in breakdown)
        return jsonify({"total": total, "breakdown": breakdown})
    finally:
        conn.close()


@app.route("/api/teachers")
def api_teachers():
    """Return total teacher count and directory table."""
    conn = get_db_connection(str(DB_PATH))
    try:
        rows = conn.execute(
            """
            SELECT id, teacher_name, classes_teaching, subject_position, experience
            FROM teachers
            ORDER BY id ASC
            """
        ).fetchall()
        teachers = [
            {
                "id": r["id"],
                "teacher_name": r["teacher_name"],
                "classes_teaching": r["classes_teaching"] or "Not specified",
                "subject_position": r["subject_position"] or "Not specified",
                "experience": r["experience"] or "Not provided",
            }
            for r in rows
        ]
        return jsonify({"total": len(teachers), "teachers": teachers})
    finally:
        conn.close()


@app.route("/api/students/search")
def api_students_search():
    """Look up student details by Class and Roll Number."""
    class_name = request.args.get("class_name", "").strip()
    roll_raw = request.args.get("roll_no", "").strip()

    if not class_name or not roll_raw:
        return jsonify({"found": False, "error": "Please select a class and enter a roll number."}), 400

    roll_digits = re.sub(r"\D", "", roll_raw)
    if not roll_digits:
        return jsonify({"found": False, "error": "Please enter a valid numeric roll number."}), 400
    roll_no = int(roll_digits)

    info = get_school_info()
    display_mode = info.get("aadhaar_display_mode", "masked")

    conn = get_db_connection(str(DB_PATH))
    try:
        rows = conn.execute(
            """
            SELECT class_name, roll_no, student_name, dob, aadhaar_no, father_name, mother_name
            FROM students
            WHERE LOWER(class_name) = LOWER(?) AND roll_no = ?
            ORDER BY id ASC
            """,
            (class_name, roll_no),
        ).fetchall()
    finally:
        conn.close()

    if not rows:
        return jsonify(
            {
                "found": False,
                "message": f"No student found in {class_name} with Roll Number {roll_no}. Please check and try again.",
            }
        )

    students = [
        {
            "student_name": r["student_name"],
            "class_name": r["class_name"],
            "roll_no": r["roll_no"],
            "father_name": r["father_name"] or "Not provided",
            "mother_name": r["mother_name"] or "Not provided",
            "aadhaar_no": format_aadhaar_for_display(r["aadhaar_no"], display_mode),
            "dob": r["dob"] or "Not provided",
        }
        for r in rows
    ]

    return jsonify(
        {
            "found": True,
            "aadhaar_mode": display_mode,
            "students": students,
            "student": students[0],
        }
    )


@app.route("/api/teachers/search")
def api_teachers_search():
    """
    Look up teacher details by Aadhaar Number (primary) or Teacher Name (fallback).
    Handles the initial Teachers details.xlsx which does not yet have an Aadhaar column.
    """
    aadhaar_raw = request.args.get("aadhaar", "").strip()
    name_raw = request.args.get("name", "").strip()

    if not aadhaar_raw and not name_raw:
        return (
            jsonify(
                {
                    "found": False,
                    "error": "Please enter a teacher's Aadhaar Number or Name to search.",
                }
            ),
            400,
        )

    conn = get_db_connection(str(DB_PATH))
    try:
        rows = []
        if aadhaar_raw:
            digits = re.sub(r"\D", "", aadhaar_raw)
            if not digits:
                return jsonify({"found": False, "error": "Please enter digits for the Aadhaar Number."}), 400
            formatted = clean_aadhaar(digits)
            rows = conn.execute(
                """
                SELECT teacher_name, classes_teaching, subject_position, aadhaar_no, experience
                FROM teachers
                WHERE REPLACE(COALESCE(aadhaar_no, ''), ' ', '') = ?
                   OR COALESCE(aadhaar_no, '') = ?
                """,
                (digits, formatted),
            ).fetchall()

            # Helpful message when no teacher has an Aadhaar uploaded yet
            if not rows and not name_raw:
                has_any_aadhaar = conn.execute(
                    "SELECT COUNT(*) FROM teachers WHERE aadhaar_no IS NOT NULL AND aadhaar_no != ''"
                ).fetchone()[0]
                if has_any_aadhaar == 0:
                    return jsonify(
                        {
                            "found": False,
                            "message": (
                                "Teacher Aadhaar numbers have not been added to the uploaded Excel file yet. "
                                "Please try searching by Teacher Name below."
                            ),
                        }
                    )

        if not rows and name_raw:
            rows = conn.execute(
                """
                SELECT teacher_name, classes_teaching, subject_position, aadhaar_no, experience
                FROM teachers
                WHERE LOWER(teacher_name) LIKE LOWER(?)
                ORDER BY id ASC
                """,
                (f"%{name_raw}%",),
            ).fetchall()
    finally:
        conn.close()

    if not rows:
        return jsonify(
            {
                "found": False,
                "message": "No matching teacher found. Please double-check the Aadhaar number or try a shorter part of the teacher's name.",
            }
        )

    teachers = [
        {
            "teacher_name": r["teacher_name"],
            "experience": r["experience"] or "Not provided",
            "classes_teaching": r["classes_teaching"] or "Not specified",
            "subject_position": r["subject_position"] or "Not specified",
        }
        for r in rows
    ]

    return jsonify({"found": True, "teachers": teachers})


@app.route("/api/principal")
def api_principal():
    """Return Principal / Headmaster and School profile data."""
    info = get_school_info()
    return jsonify(
        {
            "school_name": info.get("school_name") or "APSWREIS JR. College Jangareddygudem",
            "district": info.get("district") or "Eluru District, Jangareddygudem",
            "udise_code": info.get("udise_code") or "Not provided",
            "principal_name": info.get("principal_name") or "G.V. Lalitha Kumari",
            "principal_phone": info.get("principal_phone") or "Not provided",
            "email": info.get("email") or "Not provided",
            "principal_qualification": info.get("principal_qualification") or "Not provided",
            "updated_at": info.get("updated_at") or "Not synced yet",
        }
    )


# ---------------------------------------------------------------------------
# Admin PIN-Protected Routes
# ---------------------------------------------------------------------------

@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    """PIN-protected login page for school administrators."""
    if session.get("is_admin"):
        return redirect(url_for("admin_dashboard"))

    if request.method == "POST":
        entered_pin = request.form.get("pin", "").strip()
        # Use constant-time comparison for security hygiene
        if secrets.compare_digest(entered_pin, ADMIN_PIN):
            session["is_admin"] = True
            flash("Welcome! Admin access granted.", "success")
            return redirect(url_for("admin_dashboard"))
        flash("Incorrect Admin PIN. Please try again.", "danger")

    return render_template("admin_login.html")


@app.route("/admin/logout", methods=["POST"])
def admin_logout():
    """Log out of the admin session."""
    session.pop("is_admin", None)
    flash("You have been logged out of Admin mode.", "info")
    return redirect(url_for("home"))


@app.route("/admin")
@admin_required
def admin_dashboard():
    """Admin dashboard to upload/replace Excel files, re-sync DB, and edit school info."""
    info = get_school_info()
    conn = get_db_connection(str(DB_PATH))
    try:
        class_rows = conn.execute(
            """
            SELECT class_name, COUNT(*) AS count, MAX(source_file) AS source_file
            FROM students
            GROUP BY class_name
            """
        ).fetchall()
        classes = sorted(
            [
                {
                    "class_name": r["class_name"],
                    "count": r["count"],
                    "source_file": r["source_file"],
                }
                for r in class_rows
            ],
            key=lambda x: class_sort_key(x["class_name"]),
        )
        total_students = sum(c["count"] for c in classes)
        total_teachers = conn.execute("SELECT COUNT(*) FROM teachers").fetchone()[0]
    finally:
        conn.close()

    # List physical Excel files in uploads/
    uploaded_files = []
    for fpath in sorted(UPLOADS_DIR.iterdir(), key=lambda p: p.name.lower()):
        if fpath.is_file() and fpath.suffix.lower() in ALLOWED_EXTENSIONS and not fpath.name.startswith("~$"):
            size_kb = round(fpath.stat().st_size / 1024, 1)
            uploaded_files.append({"name": fpath.name, "size_kb": size_kb})

    return render_template(
        "admin.html",
        info=info,
        classes=classes,
        total_students=total_students,
        total_teachers=total_teachers,
        uploaded_files=uploaded_files,
        last_report=session.pop("last_sync_report", None),
    )


@app.route("/admin/upload", methods=["POST"])
@admin_required
def admin_upload():
    """Upload one or more .xlsx files to uploads/ and automatically re-sync SQLite."""
    files = request.files.getlist("excel_files")
    if not files or all(f.filename == "" for f in files):
        flash("Please select at least one Excel (.xlsx) file to upload.", "warning")
        return redirect(url_for("admin_dashboard"))

    saved_names = []
    skipped_names = []

    for file_obj in files:
        if not file_obj or not file_obj.filename:
            continue
        ext = Path(file_obj.filename).suffix.lower()
        if ext not in ALLOWED_EXTENSIONS:
            skipped_names.append(file_obj.filename)
            continue

        safe_name = safe_excel_filename(file_obj.filename)
        dest_path = UPLOADS_DIR / safe_name
        file_obj.save(dest_path)
        saved_names.append(safe_name)

    if saved_names:
        report = sync_all_excel_files(str(UPLOADS_DIR), str(DB_PATH))
        session["last_sync_report"] = report
        flash(
            f"Uploaded {len(saved_names)} file(s) and synced {report['student_count']} students "
            f"& {report['teacher_count']} teachers into the database!",
            "success",
        )
        if report["errors"]:
            flash("Some files had issues during sync: " + "; ".join(report["errors"]), "warning")
    if skipped_names:
        flash("Skipped unsupported file(s) (only .xlsx/.xls allowed): " + ", ".join(skipped_names), "warning")

    return redirect(url_for("admin_dashboard"))


@app.route("/admin/sync", methods=["POST"])
@admin_required
def admin_sync():
    """Rebuild/update SQLite tables from all Excel files currently inside uploads/."""
    report = sync_all_excel_files(str(UPLOADS_DIR), str(DB_PATH))
    session["last_sync_report"] = report
    if report["errors"]:
        flash("Database re-synced with warnings: " + "; ".join(report["errors"]), "warning")
    else:
        flash(
            f"Database re-synced cleanly from {report['files_processed']} file(s): "
            f"{report['student_count']} students and {report['teacher_count']} teachers loaded.",
            "success",
        )
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/delete-file", methods=["POST"])
@admin_required
def admin_delete_file():
    """Remove an uploaded Excel file from uploads/ and re-sync the database."""
    filename = request.form.get("filename", "").strip()
    safe_name = safe_excel_filename(filename)
    target = (UPLOADS_DIR / safe_name).resolve()

    # Safety check: ensure target stays strictly inside UPLOADS_DIR
    if target.parent != UPLOADS_DIR.resolve() or not target.is_file():
        flash("File not found.", "danger")
        return redirect(url_for("admin_dashboard"))

    target.unlink()
    report = sync_all_excel_files(str(UPLOADS_DIR), str(DB_PATH))
    session["last_sync_report"] = report
    flash(
        f"Deleted '{safe_name}' and re-synced the database ({report['student_count']} students, "
        f"{report['teacher_count']} teachers).",
        "info",
    )
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/school-info", methods=["POST"])
@admin_required
def admin_update_school_info():
    """Save editable school profile metadata and Aadhaar display preference."""
    school_name = request.form.get("school_name", "").strip()
    district = request.form.get("district", "").strip()
    udise_code = request.form.get("udise_code", "").strip()
    principal_name = request.form.get("principal_name", "").strip()
    principal_phone = request.form.get("principal_phone", "").strip()
    email = request.form.get("email", "").strip()
    principal_qualification = request.form.get("principal_qualification", "").strip()
    aadhaar_display_mode = request.form.get("aadhaar_display_mode", "masked").strip()
    if aadhaar_display_mode not in {"masked", "full"}:
        aadhaar_display_mode = "masked"

    conn = get_db_connection(str(DB_PATH))
    try:
        conn.execute(
            """
            UPDATE school_info
            SET school_name = ?,
                district = ?,
                udise_code = ?,
                principal_name = ?,
                principal_phone = ?,
                email = ?,
                principal_qualification = ?,
                aadhaar_display_mode = ?
            WHERE id = 1
            """,
            (
                school_name or "APSWREIS JR. College Jangareddygudem",
                district or "Eluru District, Jangareddygudem",
                udise_code,
                principal_name or "G.V. Lalitha Kumari",
                principal_phone,
                email,
                principal_qualification,
                aadhaar_display_mode,
            ),
        )
        conn.commit()
    finally:
        conn.close()

    flash("School details and display settings updated.", "success")
    return redirect(url_for("admin_dashboard"))


# ---------------------------------------------------------------------------
# Entry Point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    debug_mode = os.environ.get("FLASK_DEBUG", "0") == "1"
    app.run(host="0.0.0.0", port=port, debug=debug_mode)
