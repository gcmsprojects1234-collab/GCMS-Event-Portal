import os
import io
import re
import uuid
from datetime import datetime, date
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from flask import Flask, render_template, request, redirect, url_for, flash, send_file, abort
from flask_sqlalchemy import SQLAlchemy
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from config import Config

app = Flask(__name__)
app.config.from_object(Config)
db = SQLAlchemy(app)

UPLOAD_ROOT = Path(app.root_path) / "uploads"
UPLOAD_ROOT.mkdir(exist_ok=True)
ALLOWED = {"png", "jpg", "jpeg", "pdf"}

class Event(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    event_no = db.Column(db.String(40), unique=True, nullable=False)
    event_name = db.Column(db.String(200), nullable=False)
    event_date = db.Column(db.Date, nullable=False)
    event_time = db.Column(db.String(30), nullable=False)
    department = db.Column(db.String(100), nullable=False)
    faculty = db.Column(db.String(120), nullable=False)
    coordinator = db.Column(db.String(120), nullable=False)
    phone = db.Column(db.String(30), default="")
    venue = db.Column(db.String(200), nullable=False)
    club = db.Column(db.String(120), default="")
    event_type = db.Column(db.String(100), default="Co-Curricular Activity")
    target_group = db.Column(db.String(200), default="")
    expected_participants = db.Column(db.Integer, default=0)
    application_note = db.Column(db.Text, default="")
    application_status = db.Column(db.String(30), default="Auto-approved")
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    report = db.relationship("EventReport", backref="event", uselist=False, cascade="all, delete-orphan")

class EventReport(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    event_id = db.Column(db.Integer, db.ForeignKey("event.id"), unique=True, nullable=False)
    topic = db.Column(db.Text, default="")
    guest_name = db.Column(db.String(200), default="N.A.")
    guest_profile = db.Column(db.Text, default="N.A.")
    objectives = db.Column(db.Text, default="")
    methodology = db.Column(db.Text, default="")
    outcomes = db.Column(db.Text, default="")
    actual_participants = db.Column(db.Integer, default=0)
    feedback_good = db.Column(db.Integer, default=0)
    feedback_satisfactory = db.Column(db.Integer, default=0)
    feedback_average = db.Column(db.Integer, default=0)
    notice_file = db.Column(db.String(300), default="")
    attendance_file = db.Column(db.String(300), default="")
    photo_files = db.Column(db.Text, default="")
    submitted_at = db.Column(db.DateTime, default=datetime.utcnow)

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED

def save_upload(file, event_no, prefix):
    if not file or not file.filename:
        return ""
    if not allowed_file(file.filename):
        raise ValueError("Only PNG, JPG, JPEG and PDF files are allowed.")
    folder = UPLOAD_ROOT / event_no.replace("/", "_")
    folder.mkdir(parents=True, exist_ok=True)
    ext = file.filename.rsplit(".", 1)[1].lower()
    name = secure_filename(f"{prefix}_{uuid.uuid4().hex[:10]}.{ext}")
    file.save(folder / name)
    return str(Path("uploads") / folder.name / name)

def to_int(value, default=0):
    try:
        return max(0, int(value or default))
    except ValueError:
        return default

def next_event_number():
    year = date.today().year
    academic = f"{year}-{str(year+1)[-2:]}" if date.today().month >= 7 else f"{year-1}-{str(year)[-2:]}"
    prefix = f"GCMS/EVT/{academic}/"
    last = Event.query.filter(Event.event_no.like(prefix + "%")).order_by(Event.id.desc()).first()
    serial = 1
    if last:
        match = re.search(r"/(\\d+)$", last.event_no)
        if match:
            serial = int(match.group(1)) + 1
    return f"{prefix}{serial:03d}"

@app.route("/")
def index():
    events = Event.query.order_by(Event.created_at.desc()).limit(8).all()
    stats = {
        "total": Event.query.count(),
        "reports": EventReport.query.count(),
        "pending": Event.query.outerjoin(EventReport).filter(EventReport.id.is_(None)).count()
    }
    return render_template("index.html", events=events, stats=stats)

@app.route("/apply", methods=["GET", "POST"])
def apply_event():
    if request.method == "POST":
        required = ["event_name", "event_date", "event_time", "department", "faculty",
                    "coordinator", "venue"]
        missing = [field for field in required if not request.form.get(field, "").strip()]
        if missing:
            flash("Please fill all required fields.", "danger")
            return render_template("apply.html")
        try:
            event = Event(
                event_no=next_event_number(),
                event_name=request.form["event_name"].strip(),
                event_date=datetime.strptime(request.form["event_date"], "%Y-%m-%d").date(),
                event_time=request.form["event_time"].strip(),
                department=request.form["department"].strip(),
                faculty=request.form["faculty"].strip(),
                coordinator=request.form["coordinator"].strip(),
                phone=request.form.get("phone", "").strip(),
                venue=request.form["venue"].strip(),
                club=request.form.get("club", "").strip(),
                event_type=request.form.get("event_type", "Co-Curricular Activity"),
                target_group=request.form.get("target_group", "").strip(),
                expected_participants=to_int(request.form.get("expected_participants")),
                application_note=request.form.get("application_note", "").strip(),
                application_status="Auto-approved"
            )
            db.session.add(event)
            db.session.commit()
            flash(f"Application auto-approved. Event Number: {event.event_no}", "success")
            return redirect(url_for("event_detail", event_id=event.id))
        except Exception as exc:
            db.session.rollback()
            flash(f"Could not save application: {exc}", "danger")
    return render_template("apply.html")

@app.route("/events")
def events():
    rows = Event.query.order_by(Event.created_at.desc()).all()
    return render_template("events.html", events=rows)

@app.route("/event/<int:event_id>")
def event_detail(event_id):
    event = Event.query.get_or_404(event_id)
    return render_template("event_detail.html", event=event)

@app.route("/event/<int:event_id>/report", methods=["GET", "POST"])
def submit_report(event_id):
    event = Event.query.get_or_404(event_id)
    report = event.report
    if request.method == "POST":
        try:
            if report is None:
                report = EventReport(event_id=event.id)
            report.topic = request.form.get("topic", "").strip()
            report.guest_name = request.form.get("guest_name", "").strip() or "N.A."
            report.guest_profile = request.form.get("guest_profile", "").strip() or "N.A."
            report.objectives = request.form.get("objectives", "").strip()
            report.methodology = request.form.get("methodology", "").strip()
            report.outcomes = request.form.get("outcomes", "").strip()
            report.actual_participants = to_int(request.form.get("actual_participants"))
            report.feedback_good = to_int(request.form.get("feedback_good"))
            report.feedback_satisfactory = to_int(request.form.get("feedback_satisfactory"))
            report.feedback_average = to_int(request.form.get("feedback_average"))
            notice = save_upload(request.files.get("notice"), event.event_no, "notice")
            attendance = save_upload(request.files.get("attendance"), event.event_no, "attendance")
            if notice: report.notice_file = notice
            if attendance: report.attendance_file = attendance
            photos = request.files.getlist("photos")
            existing = [p for p in (report.photo_files or "").split("|") if p]
            for photo in photos:
                saved = save_upload(photo, event.event_no, "photo")
                if saved: existing.append(saved)
            report.photo_files = "|".join(existing)
            if not report.submitted_at:
                report.submitted_at = datetime.utcnow()
            db.session.add(report)
            db.session.commit()
            flash("Event report saved. You can now generate the official DOCX report.", "success")
            return redirect(url_for("event_detail", event_id=event.id))
        except ValueError as exc:
            flash(str(exc), "danger")
        except Exception as exc:
            db.session.rollback()
            flash(f"Could not save report: {exc}", "danger")
    return render_template("report_form.html", event=event, report=report)

def add_cell_text(cell, text, bold=False):
    cell.text = str(text or "")
    for p in cell.paragraphs:
        for run in p.runs:
            run.bold = bold
            run.font.name = "Times New Roman"
            run.font.size = Pt(10)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(15 if level == 1 else 12)
    r.font.color.rgb = RGBColor(31, 55, 95)
    return p

def add_label_value(doc, label, value):
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    add_cell_text(table.cell(0,0), label, True)
    add_cell_text(table.cell(0,1), value)
    doc.add_paragraph()

def add_text_section(doc, heading, body):
    p = doc.add_paragraph()
    r = p.add_run(heading)
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    for line in (body or "N.A.").splitlines():
        q = doc.add_paragraph(line)
        q.paragraph_format.space_after = Pt(4)

def add_evidence(doc, title, relative_path):
    if not relative_path:
        return
    full = Path(app.root_path) / relative_path
    if not full.exists():
        return
    doc.add_paragraph(title).runs[0].bold = True
    if full.suffix.lower() in {".jpg", ".jpeg", ".png"}:
        try:
            doc.add_picture(str(full), width=Inches(5.8))
        except Exception:
            doc.add_paragraph(f"Uploaded file: {full.name}")
    else:
        doc.add_paragraph(f"Attached supporting document: {full.name} (refer to uploaded file in portal)")


def generate_docx(event):
    """Generate a six-page report following the supplied GCMS sample layout."""
    report = event.report
    if not report:
        abort(400, "Report has not been submitted yet.")

    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(.55)
    sec.bottom_margin = Inches(.55)
    sec.left_margin = Inches(.65)
    sec.right_margin = Inches(.65)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10)

    navy = RGBColor(20, 47, 91)
    red = RGBColor(190, 20, 35)

    def centered(text, size=15, color=navy, bold=True, after=8):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(after)
        r = p.add_run(text)
        r.bold = bold
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.font.color.rgb = color
        return p

    def heading(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(text)
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)
        return p

    def table_cell(cell, text, bold=False, size=9):
        cell.text = str(text or "")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for para in cell.paragraphs:
            para.paragraph_format.space_after = Pt(2)
            for run in para.runs:
                run.bold = bold
                run.font.name = "Times New Roman"
                run.font.size = Pt(size)

    def label_table(label, value):
        t = doc.add_table(rows=1, cols=2)
        t.style = "Table Grid"
        table_cell(t.cell(0, 0), label, True)
        table_cell(t.cell(0, 1), value)
        doc.add_paragraph().paragraph_format.space_after = Pt(1)

    def section_text(label, value):
        heading(label)
        for line in (value or "N.A.").splitlines():
            p = doc.add_paragraph(line)
            p.paragraph_format.space_after = Pt(3)

    # PAGE 1 — Cover
    centered("George College of Management & Science\nChakmir, Kolkata", 21, RGBColor(31, 91, 150), True, 12)
    logo = Path(app.root_path) / "template_assets" / "image1.jpeg"
    if logo.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(logo), width=Inches(1.0))
    centered("INTERNAL QUALITY ASSURANCE CELL", 18, red, True, 18)
    building = Path(app.root_path) / "template_assets" / "image3.jpeg"
    if building.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(building), height=Inches(3.7))
    centered("REPORT OF Co-Curricular Activity", 20, navy, True, 4)
    centered(f"({event.event_no.split('/')[-2]})", 15, navy, True, 0)
    doc.add_page_break()

    # PAGE 2 — Table of contents
    centered("TABLE OF CONTENTS", 14, navy, True, 14)
    t = doc.add_table(rows=1, cols=3)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, val in enumerate(["Sl. No.", "Table of Content", "Page Number"]):
        table_cell(t.rows[0].cells[i], val, True, 10)
    row = t.add_row().cells
    for i, val in enumerate(["1", event.event_name, "3"]):
        table_cell(row[i], val, False, 10)
    doc.add_page_break()

    # PAGE 3 — Activity details
    centered("George College of Management & Science", 13)
    centered(event.club or "Event Organising Unit", 11, navy, False, 8)
    centered(f"Activity Report: {event.event_name}", 14, navy, True, 12)
    label_table("Event Number", event.event_no)
    label_table("Name of the Activity", event.event_name)
    details = [
        ("Date", event.event_date.strftime("%d/%m/%Y")),
        ("Faculty", event.faculty),
        ("Department", event.department),
        ("Name of the Coordinator", event.coordinator),
        ("Time", event.event_time),
        ("Venue", event.venue),
        ("Activity for Class/Group", event.target_group),
        ("Phone No. of the Coordinator", event.phone),
        ("IIC Event", "No"),
        ("Name of Club", event.club),
        ("Number of Participants", report.actual_participants),
        ("Nature of the Activity", event.event_type),
    ]
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    for label, value in details:
        cells = t.add_row().cells
        table_cell(cells[0], label, True)
        table_cell(cells[1], value)
    doc.add_page_break()

    # PAGE 4 — Brief information, objectives, methodology, outcomes
    centered("Brief Information about the Activity", 13, navy, True, 10)
    label_table("Topic / Subject of the Activity", report.topic or "N.A.")
    label_table("Guest Name (If Applicable)", report.guest_name or "N.A.")
    label_table("Profile of Guest (If Applicable)", report.guest_profile or "N.A.")
    section_text("Objectives for Conducting the Activity", report.objectives)
    section_text("Methodology of Execution", report.methodology)
    section_text("Outcomes of the Activity", report.outcomes)
    doc.add_page_break()

    # PAGE 5 — Notice and attendance side-by-side, like original sample
    centered("Proofs attached to the Report", 13, navy, True, 12)
    evidence = doc.add_table(rows=2, cols=2)
    evidence.style = "Table Grid"
    evidence.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_cell(evidence.cell(0, 0), "Students' Notice", True, 10)
    table_cell(evidence.cell(0, 1), "Students' Attendance", True, 10)

    def insert_evidence(cell, relative_path, empty_text):
        cell.text = ""
        if not relative_path:
            cell.paragraphs[0].add_run(empty_text)
            return
        full = Path(app.root_path) / relative_path
        if not full.exists():
            cell.paragraphs[0].add_run("Uploaded file not found")
            return
        if full.suffix.lower() in {".png", ".jpg", ".jpeg"}:
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            try:
                p.add_run().add_picture(str(full), width=Inches(2.8))
            except Exception:
                p.add_run(full.name)
        else:
            cell.paragraphs[0].add_run(f"PDF attached: {full.name}")

    insert_evidence(evidence.cell(1, 0), report.notice_file, "Notice not uploaded")
    insert_evidence(evidence.cell(1, 1), report.attendance_file, "Attendance not uploaded")
    photos = [x for x in (report.photo_files or "").split("|") if x]
    if photos:
        doc.add_paragraph()
        heading("Event Photographs")
        for photo in photos:
            full = Path(app.root_path) / photo
            if full.exists() and full.suffix.lower() in {".png", ".jpg", ".jpeg"}:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                try:
                    p.add_run().add_picture(str(full), width=Inches(4.5))
                except Exception:
                    p.add_run(full.name)
    doc.add_page_break()

    # PAGE 6 — Feedback chart and signature row
    centered("Student Feedback (with Graphical Representation)", 13, navy, True, 12)
    values = [report.feedback_good, report.feedback_satisfactory, report.feedback_average]
    labels = ["Good", "Satisfactory", "Average"]
    total = sum(values)
    if total:
        fig, ax = plt.subplots(figsize=(6.2, 3.5))
        ax.pie(values, labels=labels, autopct="%1.0f%%", startangle=90)
        ax.set_title("Percentage")
        img = io.BytesIO()
        fig.savefig(img, format="png", bbox_inches="tight", dpi=170)
        plt.close(fig)
        img.seek(0)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(img, width=Inches(5.7))
    else:
        p = doc.add_paragraph("Feedback data not provided.")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("\n\n")
    sig = doc.add_table(rows=1, cols=4)
    sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, val in enumerate(["Co-Ordinator", "IQAC", "College Seal", "Principal"]):
        table_cell(sig.cell(0, i), val, True, 10)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output

@app.route("/event/<int:event_id>/report.docx")
def download_report(event_id):
    event = Event.query.get_or_404(event_id)
    output = generate_docx(event)
    filename = secure_filename(event.event_name.replace(" ", "_")) + "_Report.docx"
    return send_file(output, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

@app.route("/uploads/<path:filename>")
def uploaded_file(filename):
    return send_file(UPLOAD_ROOT / filename, as_attachment=False)

@app.cli.command("init-db")
def init_db():
    db.create_all()
    print("Database tables created.")

with app.app_context():
    db.create_all()

if __name__ == "__main__":
    app.run(debug=True)
