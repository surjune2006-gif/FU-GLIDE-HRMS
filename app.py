import calendar
import click
import csv
import hashlib
import io
import logging
import os
import secrets
import zipfile
from datetime import date, datetime, time, timezone
from decimal import Decimal, InvalidOperation
from functools import wraps
from xml.sax.saxutils import escape

from dotenv import load_dotenv
from flask import (
    Flask, abort, flash, jsonify, make_response, redirect, render_template, request,
    send_file, send_from_directory, session, url_for,
)
from flask_login import (
    LoginManager, UserMixin, current_user, login_required, login_user,
    logout_user,
)
from flask_wtf import CSRFProtect
from mongoengine import (
    BooleanField, DateField, DateTimeField, DecimalField, IntField, StringField,
    get_db,
)
from mongoengine.base.fields import BaseField
from mongoengine.errors import MongoEngineException
from openpyxl import Workbook
from pymongo.errors import PyMongoError
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename
from mongo_store import BaseDocument, MongoStore

load_dotenv()

logger = logging.getLogger(__name__)


class TimeField(BaseField):
    def to_mongo(self, value):
        parsed = self.to_python(value)
        return parsed.isoformat(timespec="minutes") if parsed else None

    def to_python(self, value):
        if value is None or isinstance(value, time):
            return value
        return time.fromisoformat(value)

    def validate(self, value):
        try:
            self.to_python(value)
        except (TypeError, ValueError):
            self.error("Time values must use HH:MM format.")


secret_key = os.getenv("SECRET_KEY")
if not secret_key or len(secret_key) < 32 or "replace" in secret_key.lower():
    raise RuntimeError("Set SECRET_KEY to a unique random value of at least 32 characters in .env.")
mongodb_uri = os.getenv("MONGODB_URI")
if not mongodb_uri:
    raise RuntimeError("Set MONGODB_URI in your .env file before starting the HRMS.")

app = Flask(__name__)
app.config.update(
    SECRET_KEY=secret_key,
    MONGODB_URI=mongodb_uri,
    MONGODB_DATABASE=os.getenv("MONGODB_DATABASE") or None,
    MONGODB_MOCK=os.getenv("MONGODB_MOCK", "false").lower() == "true",
    MAX_CONTENT_LENGTH=5 * 1024 * 1024,
    UPLOAD_FOLDER=os.path.join(app.root_path, "uploads"),
    TERMINATION_FOLDER=os.path.join(app.root_path, "uploads", "termination-documents"),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.getenv("COOKIE_SECURE", "false").lower() == "true",
)
db = MongoStore()
db.init_app(app)
csrf = CSRFProtect(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message_category = "warning"

ROLES = ("Admin", "HR", "Manager", "Employee")
LEAVE_TYPES = ("Casual Leave", "Sick Leave", "Earned Leave", "Emergency Leave", "Permission")
ATTENDANCE_STATUSES = ("Present", "Absent", "Half Day", "Work From Home")
CLEARANCE_FIELDS = ("department_status", "assets_status", "finance_status", "hr_status")
CLEARANCE_LABELS = {
    "department_status": "Department / handover",
    "assets_status": "Company assets / IT",
    "finance_status": "Finance / outstanding dues",
    "hr_status": "HR / employment records",
}
EXIT_CLEARANCE_SECTIONS = (
    ("hr", "HR Department"),
    ("accounts", "Accounts Department"),
    ("it", "IT Department"),
    ("administration", "Administration Department"),
    ("company_assets", "Company Assets Return"),
    ("pending_dues", "Pending Dues"),
)
EXIT_CERTIFICATE_META = {
    "experience": {
        "title": "Experience Certificate",
        "description": "Review employment details from the saved employee and termination records.",
        "document_type": "experience",
    },
    "clearance": {
        "title": "Employee Clearance Certificate",
        "description": "Record each department's clearance status, remarks, and authorised signatory.",
        "document_type": "clearance",
    },
    "settlement": {
        "title": "Full & Final Settlement Certificate",
        "description": "Use the settlement amounts saved in the employee's termination record.",
        "document_type": "settlement",
    },
}


class User(UserMixin, BaseDocument):
    username = StringField(max_length=80, unique=True, required=True)
    password_hash = StringField(max_length=255, required=True)
    role = StringField(max_length=20, required=True)
    employee_id = IntField(unique=True, sparse=True, null=True)
    active = BooleanField(default=True, required=True)
    _relation_fields = {"employee": "employee_id"}

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

    @property
    def employee(self):
        return Employee.objects(id=self.employee_id).first() if self.employee_id else None


def _password_hash_algorithm(password_hash):
    if not isinstance(password_hash, str):
        return "missing"
    parts = password_hash.split("$")
    if len(parts) != 3 or not all(parts):
        return "invalid"
    algorithm = parts[0].partition(":")[0]
    return algorithm if algorithm in ("scrypt", "pbkdf2") else "other"


class Department(BaseDocument):
    name = StringField(max_length=100, unique=True, required=True)
    description = StringField(max_length=255)

    @property
    def employees(self):
        return Employee.objects(department_id=self.id)


class Employee(BaseDocument):
    employee_code = StringField(max_length=20, unique=True, required=True)
    full_name = StringField(max_length=150, required=True)
    photo_filename = StringField(max_length=255)
    date_of_birth = DateField()
    gender = StringField(max_length=30)
    mobile = StringField(max_length=30)
    email = StringField(max_length=150, unique=True, required=True)
    address = StringField()
    department_id = IntField()
    designation = StringField(max_length=100)
    joining_date = DateField()
    employment_type = StringField(max_length=50)
    manager_id = IntField()
    bank_account = StringField(max_length=100)
    bank_name = StringField(max_length=100)
    emergency_contact_name = StringField(max_length=100)
    emergency_contact_phone = StringField(max_length=30)
    active = BooleanField(default=True, required=True)
    _relation_fields = {"department": "department_id", "manager": "manager_id"}

    @property
    def department(self):
        return Department.objects(id=self.department_id).first() if self.department_id else None

    @department.setter
    def department(self, value):
        self.department_id = value.id if value else None

    @property
    def manager(self):
        return Employee.objects(id=self.manager_id).first() if self.manager_id else None

    @manager.setter
    def manager(self, value):
        self.manager_id = value.id if value else None

    @property
    def user(self):
        return User.objects(employee_id=self.id).first()

    @property
    def direct_reports(self):
        return Employee.objects(manager_id=self.id)

    @property
    def employees(self):
        return Employee.objects(department_id=self.id)

    @property
    def salaries(self):
        return Salary.objects(employee_id=self.id)

    @property
    def attendance_records(self):
        return Attendance.objects(employee_id=self.id)

    @property
    def leave_requests(self):
        return LeaveRequest.objects(employee_id=self.id)

    @property
    def termination_records(self):
        return TerminationRecord.objects(employee_id=self.id)


class Salary(BaseDocument):
    employee_id = IntField(required=True)
    month = StringField(max_length=7, required=True)
    basic = DecimalField(precision=2, default=0, required=True)
    hra = DecimalField(precision=2, default=0, required=True)
    allowances = DecimalField(precision=2, default=0, required=True)
    bonuses = DecimalField(precision=2, default=0, required=True)
    deductions = DecimalField(precision=2, default=0, required=True)
    pf = DecimalField(precision=2, default=0, required=True)
    professional_tax = DecimalField(precision=2, default=0, required=True)
    net_salary = DecimalField(precision=2, default=0, required=True)
    payment_status = StringField(max_length=20, default="Pending", required=True)
    payment_date = DateField()

    meta = {"indexes": [{"fields": ("employee_id", "month"), "unique": True}]}

    @property
    def employee(self):
        return Employee.objects(id=self.employee_id).first()


class Payslip(BaseDocument):
    salary_id = IntField(required=True, unique=True)
    generated_at = DateTimeField(default=lambda: datetime.now(timezone.utc), required=True)

    @property
    def salary(self):
        return Salary.objects(id=self.salary_id).first()


class Attendance(BaseDocument):
    employee_id = IntField(required=True)
    work_date = DateField(required=True)
    status = StringField(max_length=30, required=True)
    check_in = TimeField()
    check_out = TimeField()

    meta = {"indexes": [{"fields": ("employee_id", "work_date"), "unique": True}]}

    @property
    def employee(self):
        return Employee.objects(id=self.employee_id).first()


class LeaveRequest(BaseDocument):
    employee_id = IntField(required=True)
    leave_type = StringField(max_length=40, required=True)
    start_date = DateField(required=True)
    end_date = DateField(required=True)
    days = IntField(required=True)
    reason = StringField(required=True)
    document_filename = StringField(max_length=255)
    status = StringField(max_length=30, default="Pending Manager", required=True)
    manager_comment = StringField(max_length=255)
    hr_comment = StringField(max_length=255)
    created_at = DateTimeField(default=lambda: datetime.now(timezone.utc), required=True)

    @property
    def employee(self):
        return Employee.objects(id=self.employee_id).first()

    @property
    def approvals(self):
        return LeaveApproval.objects(leave_request_id=self.id)


class LeaveApproval(BaseDocument):
    leave_request_id = IntField(required=True)
    user_id = IntField(required=True)
    decision = StringField(max_length=20, required=True)
    comment = StringField(max_length=255)
    created_at = DateTimeField(default=lambda: datetime.now(timezone.utc), required=True)

    @property
    def leave_request(self):
        return LeaveRequest.objects(id=self.leave_request_id).first()

    @property
    def user(self):
        return User.objects(id=self.user_id).first()


class TerminationRecord(BaseDocument):
    employee_id = IntField(required=True)
    termination_reason = StringField(required=True)
    last_working_date = DateField(required=True)
    date_of_relieving = DateField(required=True)
    last_month_salary = DecimalField(precision=2, required=True)
    leave_encashment = DecimalField(precision=2, default=0, required=True)
    other_earnings = DecimalField(precision=2, default=0, required=True)
    deductions = DecimalField(precision=2, default=0, required=True)
    settlement_amount = DecimalField(precision=2, required=True)
    payment_status = StringField(max_length=20, default="Pending", required=True)
    payment_mode = StringField(max_length=50)
    payment_date = DateField()
    reference_number = StringField(max_length=60, unique=True, required=True)
    termination_date = DateField(default=date.today, required=True)
    terminated_by_user_id = IntField(required=True)
    document_generation_status = StringField(max_length=20, default="Draft", required=True)

    @property
    def employee(self):
        return Employee.objects(id=self.employee_id).first()

    @property
    def terminated_by(self):
        return User.objects(id=self.terminated_by_user_id).first()

    @property
    def clearance(self):
        return EmployeeClearance.objects(termination_id=self.id).first()

    @property
    def documents(self):
        return TerminationDocument.objects(termination_id=self.id)

    @property
    def exit_clearance_items(self):
        return ExitClearanceItem.objects(termination_id=self.id)

    @property
    def audit_events(self):
        return TerminationAudit.objects(termination_id=self.id).order_by("-created_at")


class EmployeeClearance(BaseDocument):
    termination_id = IntField(required=True, unique=True)
    employee_id = IntField(required=True)
    department_status = StringField(max_length=20, default="Pending", required=True)
    assets_status = StringField(max_length=20, default="Pending", required=True)
    finance_status = StringField(max_length=20, default="Pending", required=True)
    hr_status = StringField(max_length=20, default="Pending", required=True)
    notes = StringField()
    reviewed_by_user_id = IntField(required=True)
    reviewed_at = DateTimeField(default=lambda: datetime.now(timezone.utc), required=True)
    _relation_fields = {
        "termination": "termination_id",
        "employee": "employee_id",
        "reviewed_by": "reviewed_by_user_id",
    }

    @property
    def termination(self):
        return TerminationRecord.objects(id=self.termination_id).first()

    @property
    def employee(self):
        return Employee.objects(id=self.employee_id).first()

    @property
    def reviewed_by(self):
        return User.objects(id=self.reviewed_by_user_id).first()


class ExitClearanceItem(BaseDocument):
    termination_id = IntField(required=True)
    section_key = StringField(max_length=40, required=True)
    status = StringField(max_length=20, default="Pending", required=True)
    remarks = StringField()
    authorized_signatory = StringField(max_length=120)

    meta = {"indexes": [{"fields": ("termination_id", "section_key"), "unique": True}]}

    @property
    def termination(self):
        return TerminationRecord.objects(id=self.termination_id).first()


class TerminationDocument(BaseDocument):
    termination_id = IntField(required=True)
    employee_id = IntField(required=True)
    document_type = StringField(max_length=40, required=True)
    file_path = StringField(max_length=255, required=True)
    status = StringField(max_length=20, default="Draft", required=True)
    generated_at = DateTimeField(default=lambda: datetime.now(timezone.utc), required=True)
    generated_by_user_id = IntField(required=True)
    _relation_fields = {
        "termination": "termination_id",
        "employee": "employee_id",
        "generated_by": "generated_by_user_id",
    }

    meta = {"indexes": [{"fields": ("termination_id", "document_type"), "unique": True}]}

    @property
    def termination(self):
        return TerminationRecord.objects(id=self.termination_id).first()

    @property
    def employee(self):
        return Employee.objects(id=self.employee_id).first()

    @property
    def generated_by(self):
        return User.objects(id=self.generated_by_user_id).first()


class TerminationAudit(BaseDocument):
    termination_id = IntField(required=True)
    actor_user_id = IntField(required=True)
    action = StringField(max_length=40, required=True)
    details = StringField()
    created_at = DateTimeField(default=lambda: datetime.now(timezone.utc), required=True)

    @property
    def termination(self):
        return TerminationRecord.objects(id=self.termination_id).first()

    @property
    def actor(self):
        return User.objects(id=self.actor_user_id).first()


db.register_models([
    User, Department, Employee, Salary, Payslip, Attendance, LeaveRequest,
    LeaveApproval, TerminationRecord, EmployeeClearance, ExitClearanceItem,
    TerminationDocument, TerminationAudit,
])


@login_manager.user_loader
def load_user(user_id):
    user = db.session.get(User, int(user_id))
    if not user or not user.active:
        return None
    fingerprint = hashlib.sha256(user.password_hash.encode("utf-8")).hexdigest()
    return user if session.get("credential_fingerprint") == fingerprint else None


def roles_required(*roles):
    def decorate(view):
        @wraps(view)
        @login_required
        def wrapped(*args, **kwargs):
            if current_user.role not in roles:
                abort(403)
            return view(*args, **kwargs)
        return wrapped
    return decorate


def parse_date(value):
    return datetime.strptime(value, "%Y-%m-%d").date() if value else None


def money_value(name):
    try:
        value = Decimal(request.form.get(name, "0") or "0")
    except InvalidOperation as exc:
        raise ValueError(f"{name.replace('_', ' ').title()} must be a valid amount.") from exc
    if not value.is_finite() or value < 0:
        raise ValueError(f"{name.replace('_', ' ').title()} must be a finite, non-negative amount.")
    return value.quantize(Decimal("0.01"))


def whole_money_value(name):
    raw_value = request.form.get(name, "").strip()
    if not raw_value:
        raise ValueError(f"{name.replace('_', ' ').title()} is required.")
    try:
        value = Decimal(raw_value)
    except InvalidOperation as exc:
        raise ValueError(f"{name.replace('_', ' ').title()} must be a whole number.") from exc
    if not value.is_finite() or value < 0:
        raise ValueError(f"{name.replace('_', ' ').title()} must be a non-negative amount.")
    if value != value.to_integral_value():
        raise ValueError(f"{name.replace('_', ' ').title()} must be entered as a whole rupee amount.")
    return value.quantize(Decimal("0.01"))


def financial_year_label(day):
    start_year = day.year if day.month >= 4 else day.year - 1
    return f"{start_year}-{str(start_year + 1)[-2:]}"


def display_date(day):
    return day.strftime("%d %b %Y") if day else "Not recorded"


def money_label(amount):
    return f"INR {Decimal(amount or 0):,.2f}"


def draw_fuglide_watermark(canvas):
    logo_path = os.path.join(app.static_folder, "images", "fuglide-logo.jpeg")
    if not os.path.isfile(logo_path):
        return
    canvas.saveState()
    if hasattr(canvas, "setFillAlpha"):
        canvas.setFillAlpha(0.10)
    canvas.drawImage(
        logo_path,
        (A4[0] - 220) / 2,
        (A4[1] - 220) / 2,
        width=220,
        height=220,
        preserveAspectRatio=True,
        mask="auto",
    )
    canvas.restoreState()


def termination_document_reference(termination, document_type):
    if document_type == "settlement":
        return termination.reference_number
    prefix = {
        "experience": "EXP",
        "clearance": "CLR",
        "relieving": "REL",
    }[document_type]
    return f"FG/HR/{prefix}/{financial_year_label(termination.termination_date)}/{termination.id:04d}"


def termination_paragraph(text, style):
    return Paragraph(escape(str(text)), style)


def build_termination_pdf(termination, document_type, status):
    employee = termination.employee
    department = employee.department.name if employee.department else "Not recorded"
    designation = employee.designation or "Not recorded"
    styles = getSampleStyleSheet()
    styles["Title"].textColor = colors.HexColor("#30226b")
    styles["Title"].fontSize = 17
    styles["Title"].leading = 21
    body = styles["BodyText"]
    body.fontName = "Helvetica"
    body.fontSize = 10
    body.leading = 15
    label_style = styles["Normal"]
    label_style.fontName = "Helvetica-Bold"
    label_style.fontSize = 9
    label_style.textColor = colors.HexColor("#30226b")
    header_style = ParagraphStyle(
        "TerminationTableHeader", parent=label_style, textColor=colors.white,
    )
    total_style = ParagraphStyle(
        "TerminationTableTotal", parent=body, fontName="Helvetica-Bold",
    )

    output = io.BytesIO()
    doc = SimpleDocTemplate(
        output, pagesize=A4, rightMargin=42, leftMargin=42,
        topMargin=105, bottomMargin=60,
    )
    story = [
        Paragraph(
            escape({
                "settlement": "FULL & FINAL SETTLEMENT CERTIFICATE",
                "experience": "EXPERIENCE CERTIFICATE",
                "clearance": "EMPLOYEE CLEARANCE CERTIFICATE",
                "relieving": "RELIEVING CERTIFICATE",
            }[document_type]),
            styles["Title"],
        ),
        Spacer(1, 10),
    ]
    ref = termination_document_reference(termination, document_type)
    if document_type == "experience":
        reference_style = ParagraphStyle(
            "ExperienceReference", parent=body,
            fontName="Times-Bold", fontSize=11, leading=14,
            textColor=colors.HexColor("#1d1b29"),
        )
        date_style = ParagraphStyle(
            "ExperienceDate", parent=reference_style, alignment=2,
        )
        experience_title = ParagraphStyle(
            "ExperienceTitle", parent=styles["Title"],
            fontName="Times-Bold", fontSize=20, leading=24,
            alignment=1, textColor=colors.HexColor("#30226b"),
            underlineWidth=1, underlineOffset=-3,
        )
        whom_style = ParagraphStyle(
            "ExperienceWhom", parent=styles["Title"],
            fontName="Times-Bold", fontSize=12, leading=15,
            alignment=1, textColor=colors.HexColor("#9a4d2f"),
        )
        experience_body = ParagraphStyle(
            "ExperienceBody", parent=body,
            fontName="Times-Roman", fontSize=11.5, leading=16,
            textColor=colors.HexColor("#17151d"),
            alignment=0, spaceAfter=0,
        )
        experience_bold_body = ParagraphStyle(
            "ExperienceBoldBody", parent=experience_body,
            fontName="Times-Bold",
        )
        story = [
            Paragraph("EXPERIENCE CERTIFICATE", experience_title),
            Spacer(1, 13),
        ]
        story.extend([
            Spacer(1, 18),
            Paragraph("TO WHOMSOEVER IT MAY CONCERN", whom_style),
            Spacer(1, 16),
        ])

        gender = (employee.gender or "").strip().lower()
        title = "Ms." if gender in ("female", "woman", "f") else "Mr." if gender in ("male", "man", "m") else ""
        employee_name = f"{title} {employee.full_name}".strip()
        joining_date = employee.joining_date.strftime("%d-%m-%Y") if employee.joining_date else "Not recorded"
        relieving_date = termination.last_working_date.strftime("%d-%m-%Y")

        pronoun = "she" if title == "Ms." else "he" if title == "Mr." else "the employee"
        possessive = "her" if pronoun == "she" else "his" if pronoun == "he" else "the employee's"
        third_person = "she" if pronoun == "she" else "he" if pronoun == "he" else "the employee"
        first_sentence = (
            f"This is to certify that {escape(employee_name)} (Employee ID: "
            f"{escape(employee.employee_code)}) was employed with "
            f"FU-GLIDE Innovation Intelligence Network, Dindigul, in the "
            f"{escape(department)} Department as {escape(designation)} "
            f"from {joining_date} to {relieving_date}."
        )
        second_sentence = (
            f"During {possessive} tenure with us, {third_person} carried out {possessive} duties "
            f"with sincerity, dedication and professionalism. {third_person.capitalize()} was found "
            f"to be hardworking, punctual and a good team member, and maintained good conduct "
            f"throughout {possessive} period of employment."
        )
        if pronoun == "the employee":
            third_sentence = (
                f"The employee has been relieved from the employee's duties with effect "
                f"from {relieving_date}. We thank the employee for the employee's "
                f"contributions to the organisation and wish the employee every success "
                f"in the employee's future endeavours."
            )
        else:
            third_sentence = (
                f"{third_person.capitalize()} has been relieved from {possessive} duties with effect "
                f"from {relieving_date}. We thank {pronoun} for {possessive} "
                f"contributions to the organisation and wish {pronoun} every success "
                f"in {possessive} future endeavours."
            )
        story.extend([
            Paragraph(first_sentence, experience_body),
            Spacer(1, 12),
            Paragraph(second_sentence, experience_body),
            Spacer(1, 12),
            Paragraph(third_sentence, experience_body),
            Spacer(1, 112),
        ])
    else:
        story.append(Paragraph(f"Reference: {escape(ref)}", label_style))
        story.append(Paragraph(f"Date: {display_date(termination.termination_date)}", body))
        story.append(Spacer(1, 12))

    if document_type == "settlement":
        settlement_title = ParagraphStyle(
            "SettlementTitle", parent=styles["Title"],
            fontName="Times-Bold", fontSize=20, leading=24,
            alignment=1, textColor=colors.HexColor("#30226b"),
            underlineWidth=1, underlineOffset=-3,
        )
        settlement_body = ParagraphStyle(
            "SettlementBody", parent=body,
            fontName="Times-Roman", fontSize=11.5, leading=16,
            textColor=colors.HexColor("#17151d"),
            alignment=0, spaceAfter=0,
        )
        settlement_signature = ParagraphStyle(
            "SettlementSignature", parent=settlement_body,
            fontName="Times-Bold", fontSize=10.5, leading=14,
            alignment=1,
        )
        settlement_employee_signature = ParagraphStyle(
            "SettlementEmployeeSignature", parent=settlement_signature,
            alignment=0,
        )
        gender = (employee.gender or "").strip().lower()
        title = (
            "Ms." if gender in ("female", "woman", "f")
            else "Mr." if gender in ("male", "man", "m")
            else ""
        )
        employee_name = f"{title} {employee.full_name}".strip()
        joining_date = (
            employee.joining_date.strftime("%d-%m-%Y")
            if employee.joining_date else "Not recorded"
        )
        relieving_date = termination.last_working_date.strftime("%d-%m-%Y")

        story = [
            Paragraph("FULL & FINAL SETTLEMENT CERTIFICATE", settlement_title),
            Spacer(1, 13),
        ]
        story.append(Table(
            [[
                Paragraph(f"Ref: {escape(ref)}", settlement_body),
                Paragraph(
                    f"Date: {escape(termination.termination_date.strftime('%d-%m-%Y'))}",
                    ParagraphStyle(
                        "SettlementDateRight", parent=settlement_body,
                        fontName="Times-Bold", alignment=2,
                    ),
                ),
            ]],
            colWidths=[285, 215],
            style=TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]),
        ))
        story.extend([
            Spacer(1, 18),
            Paragraph(
                f"This is to certify that the full and final settlement of "
                f"<b>{escape(employee_name)}</b> (Employee ID: "
                f"<b>{escape(employee.employee_code)}</b>), {escape(designation)}, "
                f"of the {escape(department)} Department, for the period of service "
                f"from {joining_date} to {relieving_date}, "
                f"has been completed as detailed below:",
                settlement_body,
            ),
            Spacer(1, 14),
        ])

        table_header = ParagraphStyle(
            "SettlementTableHeader", parent=settlement_body,
            fontName="Times-Bold", fontSize=10.5, leading=13,
            textColor=colors.white,
        )
        table_body = ParagraphStyle(
            "SettlementTableBody", parent=settlement_body,
            fontName="Times-Roman", fontSize=10.5, leading=13,
        )
        settlement_rows = [
            [
                Paragraph("S.No", table_header),
                Paragraph("Particulars", table_header),
                Paragraph("Amount (₹)", table_header),
            ],
            [Paragraph("1", table_body), Paragraph("Salary for the last month (days worked)", table_body), ""],
            [Paragraph("2", table_body), Paragraph("Leave encashment (if applicable)", table_body), ""],
            [Paragraph("3", table_body), Paragraph("Other earnings / incentives", table_body), ""],
            [Paragraph("", table_body), Paragraph("Gross amount payable (A)", table_body), ""],
            [Paragraph("4", table_body), Paragraph("Less: Advances / recoveries / deductions (B)", table_body), ""],
            [Paragraph("", table_body), Paragraph("Net amount paid (A − B)", table_body), ""],
        ]
        settlement_table = Table(
            settlement_rows,
            colWidths=[45, 355, 100],
            rowHeights=[32, 34, 34, 34, 34, 34, 34],
        )
        settlement_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4c3b9c")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#40384f")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 1), (0, -1), "CENTER"),
            ("LEFTPADDING", (0, 0), (-1, -1), 7),
            ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ]))
        story.extend([
            settlement_table,
            Spacer(1, 13),
            Paragraph("Mode of payment: ____________________", settlement_body),
            Paragraph("Date of payment: ____________________", settlement_body),
            Spacer(1, 12),
            Paragraph(
                "With this payment, all dues payable by the company to "
                "her, and by her to the company, stand fully settled, "
                "and neither party has any further claim against the other.",
                settlement_body,
            ),
            Spacer(1, 18),
        ])

        left_signature = Table(
            [[Paragraph("Employee Signature", settlement_employee_signature)],
             [Spacer(1, 42)],
             [Paragraph("________________________________", settlement_employee_signature)],
             [Paragraph("Date: ______________", settlement_employee_signature)]],
            colWidths=[240],
        )
        right_signature = Table(
            [[Paragraph(
                "For Fu-Glide Innovation Intelligence Network<br/><br/>"
                "Founder<br/><i>(Company Seal)</i>",
                settlement_signature,
            )]],
            colWidths=[260],
        )
        signature_table = Table(
            [[left_signature, right_signature]],
            colWidths=[240, 260],
            rowHeights=[120],
        )
        signature_table.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
            ("ALIGN", (1, 0), (1, 0), "RIGHT"),
        ]))
        story.append(signature_table)
    elif document_type == "clearance":
        clearance = termination.clearance
        clearance_items = [
            (label, getattr(clearance, field) if clearance else "Pending")
            for field, label in CLEARANCE_LABELS.items()
        ]
        all_clear = all(value == "Cleared" for _, value in clearance_items)
        story.extend([
            Paragraph("TO WHOMSOEVER IT MAY CONCERN", label_style),
            Spacer(1, 15),
            Paragraph(f"Employee name: {escape(employee.full_name)}", body),
            Paragraph(f"Employee ID: {escape(employee.employee_code)}", body),
            Paragraph(f"Department: {escape(department)}", body),
            Paragraph(f"Designation: {escape(designation)}", body),
            Paragraph(f"Date of joining: {escape(display_date(employee.joining_date))}", body),
            Paragraph(f"Last working date: {escape(display_date(termination.last_working_date))}", body),
            Paragraph(f"Date of relieving: {escape(display_date(termination.date_of_relieving))}", body),
            Spacer(1, 18),
            Paragraph(
                "This certificate records the employee exit-clearance checklist maintained by FU-GLIDE Innovation Intelligence Network.",
                body,
            ),
            Spacer(1, 14),
        ])
        story.extend([
            Paragraph(f"{escape(label)}: {escape(value)}", body)
            for label, value in clearance_items
        ])
        story.extend([
            Spacer(1, 14),
            Paragraph(
                "All listed clearance items have been recorded as cleared by authorised HR."
                if all_clear else
                "Clearance is still in progress. This draft does not certify that all company property, handovers, or dues are cleared.",
                body,
            ),
            Spacer(1, 35),
            Paragraph("Employee signature: ________________________________    Date: ______________", body),
            Spacer(1, 28),
            Paragraph('<para align="right">Founder / authorised signatory: ________________________________<br/>'
                      '(Company Seal)</para>', body),
        ])
    elif document_type != "experience":
        story.extend([
            Paragraph("TO WHOMSOEVER IT MAY CONCERN", label_style),
            Spacer(1, 15),
            Paragraph(f"Employee name: {escape(employee.full_name)}", body),
            Paragraph(f"Employee ID: {escape(employee.employee_code)}", body),
            Paragraph(f"Department: {escape(department)}", body),
            Paragraph(f"Designation: {escape(designation)}", body),
            Paragraph(f"Date of joining: {escape(display_date(employee.joining_date))}", body),
            Paragraph(f"Last working date: {escape(display_date(termination.last_working_date))}", body),
            Paragraph(f"Date of relieving: {escape(display_date(termination.date_of_relieving))}", body),
            Spacer(1, 18),
        ])
        story.append(Paragraph(
            f"This is to confirm that {escape(employee.full_name)} (Employee ID: "
            f"{escape(employee.employee_code)}) has been relieved from the duties of "
            f"{escape(designation)} in the {escape(department)} department with effect from "
            f"{display_date(termination.last_working_date)}. The date of relieving is "
            f"{display_date(termination.date_of_relieving)}.",
            body,
        ))
        story.extend([
            Spacer(1, 12),
            Paragraph(
                "We thank the employee for their service and wish them success in future endeavours.",
                body,
            ),
            Spacer(1, 45),
            Paragraph("Founder / authorised signatory: ________________________________", body),
            Paragraph("Company seal: [ Official seal to be applied by the company ]", body),
        ])

    def draw_letterhead(canvas, _):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#bc963c"))
        canvas.setLineWidth(1.2)
        canvas.line(42, A4[1] - 82, A4[0] - 42, A4[1] - 82)
        logo_path = os.path.join(app.static_folder, "images", "fuglide-logo.jpeg")
        if os.path.isfile(logo_path):
            canvas.drawImage(logo_path, 42, A4[1] - 73, width=62, height=48, preserveAspectRatio=True, mask="auto")
        canvas.setFillColor(colors.HexColor("#30226b"))
        canvas.setFont("Helvetica-Bold", 11)
        canvas.drawRightString(A4[0] - 42, A4[1] - 39, "FU-GLIDE Innovation Intelligence Network")
        canvas.setFillColor(colors.HexColor("#6b6878"))
        canvas.setFont("Helvetica", 7.5)
        canvas.drawRightString(A4[0] - 42, A4[1] - 53, "38B RMV Complex, Palani Road, Dindigul - 624003, Tamil Nadu")
        canvas.drawRightString(A4[0] - 42, A4[1] - 65, "+91 75500 65583  |  fuglide@gmail.com  |  www.fuglide.com")
        canvas.setStrokeColor(colors.HexColor("#bc963c"))
        canvas.line(42, 42, A4[0] - 42, 42)
        canvas.setFillColor(colors.HexColor("#6b6878"))
        canvas.setFont("Helvetica", 7.5)
        canvas.drawCentredString(A4[0] / 2, 29, "FU-GLIDE Innovation Intelligence Network  |  Dindigul  |  www.fuglide.com")
        draw_fuglide_watermark(canvas)
        if document_type == "experience":
            canvas.setStrokeColor(colors.HexColor("#30226b"))
            canvas.setLineWidth(1)
            canvas.line(174, A4[1] - 145, 438, A4[1] - 145)
            canvas.setFillColor(colors.HexColor("#1d1b29"))
            canvas.setFont("Times-Bold", 11)
            canvas.drawString(42, A4[1] - 192, f"Ref: {ref}")
            canvas.drawRightString(A4[0] - 42, A4[1] - 192,
                                   f"Date: {termination.termination_date.strftime('%d-%m-%Y')}")
            canvas.setFillColor(colors.HexColor("#17151d"))
            canvas.setFont("Times-Bold", 10.5)
            canvas.drawRightString(A4[0] - 42, 220, "For Fu-Glide Innovation Intelligence Network")
            canvas.setFont("Times-Bold", 12)
            canvas.drawRightString(A4[0] - 42, 178, "Founder")
            canvas.setFillColor(colors.HexColor("#30226b"))
            canvas.setFont("Times-Italic", 9)
            canvas.drawRightString(A4[0] - 42, 164, "(Company Seal)")
        canvas.restoreState()

    doc.build(story, onFirstPage=draw_letterhead, onLaterPages=draw_letterhead)
    output.seek(0)
    return output.getvalue()


def build_exit_clearance_pdf(termination, clearance_items):
    employee = termination.employee
    department = employee.department.name if employee.department else "Not recorded"
    designation = employee.designation or "Not recorded"
    items_by_section = {item.section_key: item for item in clearance_items}
    styles = getSampleStyleSheet()
    styles["Title"].textColor = colors.HexColor("#30226b")
    styles["Title"].fontSize = 20
    styles["Title"].leading = 24
    body = ParagraphStyle(
        "ExitClearanceBody", parent=styles["BodyText"],
        fontName="Times-Roman", fontSize=11, leading=15,
        textColor=colors.HexColor("#17151d"),
    )
    label_style = ParagraphStyle(
        "ExitClearanceLabel", parent=body,
        fontName="Times-Bold", textColor=colors.HexColor("#30226b"),
        fontSize=11,
    )
    header_style = ParagraphStyle(
        "ExitClearanceHeader", parent=label_style, textColor=colors.white,
        fontSize=10.5, leading=13,
    )
    table_body = ParagraphStyle(
        "ExitClearanceTableBody", parent=body,
        fontName="Times-Roman", fontSize=10, leading=13,
    )
    title_style = ParagraphStyle(
        "ExitClearanceTitle", parent=styles["Title"],
        fontName="Times-Bold", fontSize=20, leading=24,
        alignment=1, textColor=colors.HexColor("#30226b"),
        underlineWidth=1, underlineOffset=-3,
    )
    name_style = ParagraphStyle(
        "ExitClearanceName", parent=body,
        fontName="Times-Bold", fontSize=11.5, leading=15,
    )
    signature_style = ParagraphStyle(
        "ExitClearanceSignature", parent=body,
        fontName="Times-Bold", fontSize=10.5, leading=14,
        alignment=1,
    )

    output = io.BytesIO()
    doc = SimpleDocTemplate(
        output, pagesize=A4, rightMargin=42, leftMargin=42,
        topMargin=105, bottomMargin=60,
    )
    reference = termination_document_reference(termination, "clearance")
    gender = (employee.gender or "").strip().lower()
    title = "Ms." if gender in ("female", "woman", "f") else "Mr." if gender in ("male", "man", "m") else ""
    employee_name = f"{title} {employee.full_name}".strip()
    joining_date = display_date(employee.joining_date)
    relieving_date = display_date(termination.date_of_relieving)
    pronoun = "her" if title == "Ms." else "his" if title == "Mr." else "the employee"

    story = [
        Paragraph("EMPLOYEE CLEARANCE CERTIFICATE", title_style),
        Spacer(1, 16),
    ]
    story.append(Table(
        [[
            Paragraph(f"Ref: {escape(reference)}", label_style),
            Paragraph(
                f"Date: {escape(termination.termination_date.strftime('%d-%m-%Y'))}",
                ParagraphStyle(
                    "ExitClearanceDateRight", parent=label_style,
                    alignment=2,
                ),
            ),
        ]],
        colWidths=[285, 215],
        style=TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]),
    ))
    story.extend([
        Spacer(1, 18),
        Paragraph(
            f"This is to certify that {escape(employee_name)} "
            f"(Employee ID: {escape(employee.employee_code)}), "
            f"{escape(designation)}, of the {escape(department)} Department, "
            f"who served FU-GLIDE Innovation Intelligence Network from "
            f"{joining_date} to {relieving_date}, has completed the exit clearance "
            f"process. The status from each department is given below:",
            body,
        ),
        Spacer(1, 14),
    ])

    display_rows = (
        ("company_assets", "Reporting Manager – Work handover"),
        ("accounts", "Finance & Accounts – Advances / dues"),
        ("administration", "Admin – ID card, keys, company assets"),
        ("it", "IT – Laptop, email & system access"),
        ("pending_dues", "Training / Library – Materials & kits"),
        ("hr", "HR – Exit formalities & documents"),
    )
    clearance_rows = [[
        Paragraph("S.No", header_style),
        Paragraph("Department / Item", header_style),
        Paragraph("Status", header_style),
        Paragraph("Remarks", header_style),
    ]]
    for index, (section_key, section_label) in enumerate(display_rows, start=1):
        item = items_by_section.get(section_key)
        status_value = item.status if item else "Pending"
        remarks = item.remarks if item and item.remarks else ""
        clearance_rows.append([
            Paragraph(str(index), table_body),
            Paragraph(escape(section_label), table_body),
            Paragraph(escape(status_value), table_body),
            Paragraph(escape(remarks), table_body),
        ])

    clearance_table = Table(
        clearance_rows,
        colWidths=[45, 210, 85, 160],
        rowHeights=[32, 42, 42, 42, 42, 42, 42],
        repeatRows=1,
    )
    clearance_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4c3b9c")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#40384f")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 1), (0, -1), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.extend([
        clearance_table,
        Spacer(1, 18),
        Paragraph(
            f"There are no dues or company property pending against {pronoun} "
            f"as on {relieving_date}. "
            f"{'She' if title == 'Ms.' else 'He' if title == 'Mr.' else 'The employee'} "
            f"is hereby relieved of all responsibilities towards the company.",
            body,
        ),
        Spacer(1, 70),
        Table(
            [[
                "",
                Paragraph(
                    "For FU-GLIDE Innovation Intelligence Network<br/><br/><br/>"
                    "Founder<br/><i>(Company Seal)</i>",
                    signature_style,
                ),
            ]],
            colWidths=[240, 260],
            rowHeights=[100],
            style=TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
                ("ALIGN", (1, 0), (1, 0), "RIGHT"),
            ]),
        ),
    ])

    def draw_letterhead(canvas, _):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#bc963c"))
        canvas.setLineWidth(1.2)
        canvas.line(42, A4[1] - 82, A4[0] - 42, A4[1] - 82)
        logo_path = os.path.join(app.static_folder, "images", "fuglide-logo.jpeg")
        if os.path.isfile(logo_path):
            canvas.drawImage(
                logo_path, 42, A4[1] - 73, width=62, height=48,
                preserveAspectRatio=True, mask="auto",
            )
        canvas.setFillColor(colors.HexColor("#30226b"))
        canvas.setFont("Helvetica-Bold", 11)
        canvas.drawRightString(A4[0] - 42, A4[1] - 39, "FU-GLIDE Innovation Intelligence Network")
        canvas.setFillColor(colors.HexColor("#6b6878"))
        canvas.setFont("Helvetica", 7.5)
        canvas.drawRightString(A4[0] - 42, A4[1] - 53, "38B RMV Complex, Palani Road, Dindigul - 624003, Tamil Nadu")
        canvas.drawRightString(A4[0] - 42, A4[1] - 65, "+91 75500 65583  |  fuglide@gmail.com  |  www.fuglide.com")
        canvas.setStrokeColor(colors.HexColor("#bc963c"))
        canvas.line(42, 42, A4[0] - 42, 42)
        canvas.setFillColor(colors.HexColor("#6b6878"))
        canvas.setFont("Helvetica", 7.5)
        canvas.drawCentredString(A4[0] / 2, 29, "FU-GLIDE Innovation Intelligence Network  |  Dindigul  |  www.fuglide.com")
        draw_fuglide_watermark(canvas)
        canvas.restoreState()

    doc.build(story, onFirstPage=draw_letterhead, onLaterPages=draw_letterhead)
    output.seek(0)
    return output.getvalue()


def allowed_upload(field, allowed):
    upload = request.files.get(field)
    if not upload or not upload.filename:
        return None
    name = secure_filename(upload.filename)
    extension = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    if extension not in allowed:
        raise ValueError(f"Unsupported {field.replace('_', ' ')} file type.")
    os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
    saved = f"{secrets.token_hex(12)}.{extension}"
    upload.save(os.path.join(app.config["UPLOAD_FOLDER"], saved))
    return saved


@app.context_processor
def inject_globals():
    now = datetime.now()
    return {
        "company_name": "FU-GLIDE Innovation Intelligence Network",
        "today_label": now.strftime("%A, %d %B %Y"),
        "today_date": date.today().isoformat(),
        "now_hour": now.hour,
    }


def exit_records_for_selection():
    records = sorted(
        TerminationRecord.query.all(),
        key=lambda record: (
            record.termination_date or date.min,
            record.id or 0,
        ),
        reverse=True,
    )
    latest_by_employee = {}
    for record in records:
        latest_by_employee.setdefault(record.employee_id, record)
    return sorted(
        latest_by_employee.values(),
        key=lambda record: (
            record.employee.full_name.casefold() if record.employee else ""
        ),
    )


def exit_certificate_page(certificate_type):
    meta = EXIT_CERTIFICATE_META[certificate_type]
    records = exit_records_for_selection()
    selected_employee_id = request.args.get("employee_id", type=int)
    selected_termination = next(
        (record for record in records if record.employee_id == selected_employee_id),
        None,
    )
    if selected_employee_id and selected_termination is None:
        flash("Choose an employee with a saved termination record.", "warning")
    clearance_items = {}
    if selected_termination:
        clearance_items = {
            item.section_key: item
            for item in selected_termination.exit_clearance_items
        }
    return render_template(
        "exit_certificate.html",
        certificate_type=certificate_type,
        certificate_title=meta["title"],
        certificate_description=meta["description"],
        records=records,
        selected_termination=selected_termination,
        clearance_sections=EXIT_CLEARANCE_SECTIONS,
        clearance_items=clearance_items,
    )


def exit_termination_for_employee(employee_id):
    termination = TerminationRecord.query.filter_by(employee_id=employee_id).order_by(
        "-termination_date", "-id",
    ).first()
    if termination is None:
        abort(404)
    return termination


def exit_certificate_pdf(termination, certificate_type):
    if certificate_type == "clearance":
        return build_exit_clearance_pdf(
            termination, termination.exit_clearance_items,
        )
    return build_termination_pdf(
        termination, certificate_type, termination.document_generation_status,
    )


@app.route("/exit-management")
@roles_required("Admin", "HR")
def exit_management():
    return render_template(
        "exit_management.html",
        records=exit_records_for_selection(),
    )


@app.route("/exit-management/experience")
@roles_required("Admin", "HR")
def exit_management_experience():
    return exit_certificate_page("experience")


@app.route("/exit-management/clearance", methods=["GET", "POST"])
@roles_required("Admin", "HR")
def exit_management_clearance():
    if request.method == "POST":
        employee_id = request.form.get("employee_id", type=int)
        if not employee_id:
            abort(400)
        termination = exit_termination_for_employee(employee_id)
        try:
            saved_items = {
                item.section_key: item
                for item in termination.exit_clearance_items
            }
            for section_key, _ in EXIT_CLEARANCE_SECTIONS:
                status = request.form.get(f"{section_key}_status", "")
                if status not in ("Pending", "Cleared"):
                    raise ValueError("Choose Pending or Cleared for every clearance item.")
                remarks = request.form.get(f"{section_key}_remarks", "").strip()
                signatory = request.form.get(f"{section_key}_signatory", "").strip()
                if len(remarks) > 2000 or len(signatory) > 120:
                    raise ValueError("Clearance remarks or signatory name exceeds the allowed length.")
                item = saved_items.get(section_key)
                if item is None:
                    item = ExitClearanceItem(
                        termination_id=termination.id,
                        section_key=section_key,
                    )
                    db.session.add(item)
                item.status = status
                item.remarks = remarks or None
                item.authorized_signatory = signatory or None
            db.session.add(TerminationAudit(
                termination_id=termination.id,
                actor_user_id=current_user.id,
                action="exit_clearance_updated",
                details="Updated the six-section employee exit certificate clearance checklist.",
            ))
            db.session.commit()
        except ValueError as exc:
            db.session.rollback()
            flash(str(exc), "danger")
        except (MongoEngineException, PyMongoError):
            db.session.rollback()
            app.logger.exception(
                "Unable to save exit certificate clearance for termination_id=%s.",
                termination.id,
            )
            flash("Clearance details could not be saved. Check the server log.", "danger")
        else:
            flash("Employee clearance details saved.", "success")
        return redirect(url_for(
            "exit_management_clearance", employee_id=employee_id,
        ))
    return exit_certificate_page("clearance")


@app.route("/exit-management/settlement", methods=["GET", "POST"])
@roles_required("Admin", "HR")
def exit_management_settlement():
    if request.method == "POST":
        employee_id = request.form.get("employee_id", type=int)
        if not employee_id:
            abort(400)
        termination = exit_termination_for_employee(employee_id)
        created_paths = []
        previous_paths = []
        try:
            if termination.payment_status == "Paid":
                raise ValueError(
                    "This settlement is marked Paid and cannot be changed here."
                )
            last_month_salary = whole_money_value("last_month_salary")
            leave_encashment = whole_money_value("leave_encashment")
            other_earnings = whole_money_value("other_earnings")
            deductions = whole_money_value("settlement_deductions")
            gross_amount = last_month_salary + leave_encashment + other_earnings
            settlement_amount = gross_amount - deductions
            if settlement_amount < 0:
                raise ValueError("Deductions cannot exceed the gross settlement amount.")

            termination.last_month_salary = last_month_salary
            termination.leave_encashment = leave_encashment
            termination.other_earnings = other_earnings
            termination.deductions = deductions
            termination.settlement_amount = settlement_amount
            created_paths, previous_paths = replace_available_termination_pdfs(
                termination, "Draft", current_user,
            )
            db.session.add(TerminationAudit(
                termination_id=termination.id,
                actor_user_id=current_user.id,
                action="settlement_updated",
                details=(
                    "HR updated whole-rupee settlement inputs; gross and net "
                    "amounts were recalculated."
                ),
            ))
            db.session.commit()
        except ValueError as exc:
            db.session.rollback()
            remove_old_termination_pdfs(created_paths)
            flash(str(exc), "danger")
        except (OSError, MongoEngineException, PyMongoError):
            db.session.rollback()
            remove_old_termination_pdfs(created_paths)
            app.logger.exception(
                "Unable to update settlement for termination_id=%s.",
                termination.id,
            )
            flash("Settlement could not be saved. Check the server log.", "danger")
        else:
            remove_old_termination_pdfs(previous_paths)
            flash(
                "Settlement saved. Gross and net amounts were recalculated; "
                "the certificates are now drafts for review.",
                "success",
            )
        return redirect(url_for(
            "exit_management_settlement", employee_id=employee_id,
        ))
    return exit_certificate_page("settlement")


@app.route(
    "/exit-management/<string:certificate_type>/<int:employee_id>/preview"
)
@roles_required("Admin", "HR")
def exit_management_preview(certificate_type, employee_id):
    if certificate_type not in EXIT_CERTIFICATE_META:
        abort(404)
    termination = exit_termination_for_employee(employee_id)
    pdf = exit_certificate_pdf(termination, certificate_type)
    return send_file(
        io.BytesIO(pdf),
        mimetype="application/pdf",
        as_attachment=False,
        download_name=(
            f"{EXIT_CERTIFICATE_META[certificate_type]['title'].replace(' ', '-')}-"
            f"{secure_filename(termination.employee.employee_code)}.pdf"
        ),
    )


@app.route(
    "/exit-management/<string:certificate_type>/<int:employee_id>/download"
)
@roles_required("Admin", "HR")
def exit_management_download(certificate_type, employee_id):
    if certificate_type not in EXIT_CERTIFICATE_META:
        abort(404)
    termination = exit_termination_for_employee(employee_id)
    pdf = exit_certificate_pdf(termination, certificate_type)
    return send_file(
        io.BytesIO(pdf),
        mimetype="application/pdf",
        as_attachment=True,
        download_name=(
            f"{EXIT_CERTIFICATE_META[certificate_type]['title'].replace(' ', '-')}-"
            f"{secure_filename(termination.employee.employee_code)}.pdf"
        ),
    )


@app.route("/")
@login_required
def dashboard():
    today = date.today()
    month_key = today.strftime("%Y-%m")
    total = Employee.query.count()
    active = Employee.query.filter_by(active=True).count()
    on_leave = sum(
        1 for leave in LeaveRequest.query.filter_by(status="Approved").all()
        if leave.start_date <= today <= leave.end_date
    )
    attendance_today = Attendance.query.filter_by(work_date=today).count()
    monthly_salary = sum(
        (row.net_salary for row in Salary.objects(month=month_key)),
        Decimal("0"),
    )
    pending = LeaveRequest.query.filter(
        status__in=["Pending Manager", "Pending HR"]
    ).count()
    if current_user.role == "Manager" and current_user.employee_id:
        recent = Employee.query.filter_by(manager_id=current_user.employee_id).order_by("-id").limit(6).all()
        pending = sum(
            1 for leave in LeaveRequest.query.filter_by(status="Pending Manager").all()
            if leave.employee and leave.employee.manager_id == current_user.employee_id
        )
    elif current_user.role == "Employee":
        recent = Employee.query.filter_by(id=current_user.employee_id).all()
        pending = LeaveRequest.query.filter_by(
            employee_id=current_user.employee_id,
        ).filter(status__in=["Pending Manager", "Pending HR"]).count()
    else:
        recent = Employee.query.order_by("-id").limit(6).all()
    if current_user.role not in ("Admin", "HR"):
        monthly_salary = None
    return render_template(
        "dashboard.html", total=total, active=active, on_leave=on_leave,
        attendance_today=attendance_today, monthly_salary=monthly_salary,
        pending=pending, recent=recent,
    )


@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        portal = request.form.get("role")
        try:
            user = User.query.filter_by(username=username).first()
        except (MongoEngineException, PyMongoError) as error:
            logger.error(
                "Login rejected: MongoDB user lookup failed (error_type=%s).",
                type(error).__name__,
            )
            user = None
            failure_reason = "database_lookup_failed"
        else:
            failure_reason = None

        if failure_reason is None and user is None:
            failure_reason = "user_not_found"
        elif failure_reason is None and not user.active:
            failure_reason = "account_inactive"
        elif failure_reason is None and user.role != portal:
            failure_reason = "portal_mismatch"
        elif failure_reason is None and (
            not isinstance(user.password_hash, str) or not user.password_hash
        ):
            failure_reason = "password_hash_missing"
        elif failure_reason is None:
            hash_algorithm = _password_hash_algorithm(user.password_hash)
            try:
                password_matches = user.check_password(request.form.get("password", ""))
            except (TypeError, ValueError):
                logger.warning(
                    "Password verification failed (result=invalid_hash, algorithm=%s).",
                    hash_algorithm,
                )
                failure_reason = "password_hash_invalid"
            else:
                logger.info(
                    "Password verification completed (result=%s, algorithm=%s).",
                    "matched" if password_matches else "mismatch",
                    hash_algorithm,
                )
                if password_matches:
                    login_user(user)
                    session["credential_fingerprint"] = hashlib.sha256(
                        user.password_hash.encode("utf-8")
                    ).hexdigest()
                    logger.info("Login succeeded (role=%s).", user.role)
                    return redirect(url_for("dashboard"))
                failure_reason = "password_mismatch"

        logger.warning("Login rejected (reason=%s).", failure_reason)
        flash("The username, password, or portal selection is incorrect.", "danger")
    return render_template("login.html", roles=ROLES)


@app.route("/_temporary/auth-diagnostics", methods=["GET"])
def temporary_auth_diagnostics():
    diagnostic_token = os.getenv("HRMS_DIAGNOSTIC_TOKEN", "")
    if len(diagnostic_token) < 32 or not diagnostic_token.isascii():
        response = jsonify(error="not_found")
        response.headers["Cache-Control"] = "no-store"
        return response, 404

    authorization = request.headers.get("Authorization", "")
    scheme, separator, provided_token = authorization.partition(" ")
    if (
        not separator
        or scheme.lower() != "bearer"
        or not provided_token
        or not provided_token.isascii()
        or " " in provided_token
        or not secrets.compare_digest(provided_token, diagnostic_token)
    ):
        response = jsonify(error="unauthorized")
        response.headers["Cache-Control"] = "no-store"
        response.headers["WWW-Authenticate"] = "Bearer"
        return response, 401

    database_name = None
    try:
        database = get_db()
        database_name = database.name
        database.command("ping")
        admin = User.query.filter_by(username="admin").first()
    except (MongoEngineException, PyMongoError) as error:
        logger.error(
            "Temporary auth diagnostics failed (error_type=%s).",
            type(error).__name__,
        )
        response = jsonify(
            status="error",
            database=database_name,
            mongo_connected=False,
            error="database_unavailable",
        )
        response.headers["Cache-Control"] = "no-store"
        return response, 503

    response = jsonify(
        status="ok",
        database=database_name,
        mongo_connected=True,
        admin_exists=admin is not None,
        admin_active=bool(admin.active) if admin else None,
        admin_role_is_admin=admin.role == "Admin" if admin else None,
        admin_password_hash_algorithm=(
            _password_hash_algorithm(admin.password_hash) if admin else None
        ),
    )
    response.headers["Cache-Control"] = "no-store"
    return response


ADMIN_RESET_ENDPOINT_PATH = "/_temporary/admin-password-reset"


def _no_store_json(payload, status=200, headers=None):
    response = jsonify(payload)
    response.status_code = status
    response.headers["Cache-Control"] = "no-store"
    response.headers["Pragma"] = "no-cache"
    if headers:
        response.headers.update(headers)
    return response


@app.route(ADMIN_RESET_ENDPOINT_PATH, methods=["POST"])
@csrf.exempt
def temporary_admin_password_reset():
    reset_token = os.getenv("HRMS_ADMIN_RESET_TOKEN", "")
    if len(reset_token) < 32 or not reset_token.isascii():
        return _no_store_json({"error": "not_found"}, 404)

    forwarded_proto = request.headers.get("X-Forwarded-Proto", "").split(",", 1)[0]
    if not request.is_secure and forwarded_proto.strip().lower() != "https":
        return _no_store_json({"error": "https_required"}, 400)

    scheme, separator, provided_token = request.headers.get(
        "Authorization", ""
    ).partition(" ")
    if (
        not separator
        or scheme.lower() != "bearer"
        or not provided_token
        or not provided_token.isascii()
        or " " in provided_token
        or not secrets.compare_digest(provided_token, reset_token)
    ):
        return _no_store_json(
            {"error": "unauthorized"},
            401,
            {"WWW-Authenticate": "Bearer"},
        )

    payload = request.get_json(silent=True)
    if not isinstance(payload, dict) or set(payload) != {"new_password"}:
        return _no_store_json({"error": "invalid_request"}, 400)

    new_password = payload["new_password"]
    if not isinstance(new_password, str) or not 12 <= len(new_password) <= 128:
        return _no_store_json(
            {"error": "password_length_invalid", "minimum_length": 12},
            400,
        )

    # Flask-Login may have tracked a different account for this request.
    db.session.rollback()
    try:
        admin = User.query.filter_by(username="admin").first()
    except (MongoEngineException, PyMongoError) as error:
        logger.error(
            "Temporary admin password reset lookup failed (error_type=%s).",
            type(error).__name__,
        )
        return _no_store_json({"error": "database_unavailable"}, 503)

    if admin is None:
        return _no_store_json({"error": "admin_not_found"}, 404)
    if admin.username != "admin" or admin.role != "Admin":
        return _no_store_json({"error": "admin_account_invalid"}, 409)

    admin.set_password(new_password)
    try:
        db.session.commit()
    except (MongoEngineException, PyMongoError) as error:
        db.session.rollback()
        logger.error(
            "Temporary admin password reset commit failed (error_type=%s).",
            type(error).__name__,
        )
        return _no_store_json({"error": "database_unavailable"}, 503)

    logger.info("Temporary admin password reset completed.")
    return _no_store_json({"status": "ok", "message": "Admin password updated."})


@app.after_request
def prevent_admin_reset_response_caching(response):
    if request.path == ADMIN_RESET_ENDPOINT_PATH:
        response.headers["Cache-Control"] = "no-store"
        response.headers["Pragma"] = "no-cache"
    return response


@app.cli.command("check-admin")
def check_admin():
    try:
        database = get_db()
        database.command("ping")
        user = User.query.filter_by(username="admin").first()
    except (MongoEngineException, PyMongoError) as error:
        click.echo(
            f"DATABASE CHECK FAILED: MongoDB query failed "
            f"(error_type={type(error).__name__})."
        )
        raise click.ClickException(
            "Check the Render MongoDB settings and Atlas network access."
        ) from None

    click.echo(f"MongoDB ping succeeded. Selected database: {database.name}")
    if user is None:
        click.echo("RESULT: Admin account does not exist in this database.")
        return

    click.echo("Admin account found.")
    click.echo(f"Role is Admin: {user.role == 'Admin'}")
    click.echo(f"Account is active: {bool(user.active)}")
    click.echo(f"Password hash is present: {bool(user.password_hash)}")
    click.echo("Password correctness cannot be checked without entering a password.")


@app.cli.command("reset-admin-password")
def reset_admin_password():
    """Set the existing Admin password using a hidden interactive prompt."""
    try:
        user = User.query.filter_by(username="admin").first()
    except (MongoEngineException, PyMongoError):
        raise click.ClickException(
            "Could not read the Admin account. Check MongoDB connectivity."
        ) from None

    if user is None:
        raise click.ClickException(
            "The Admin account does not exist. Run 'flask --app app init-db' first."
        )
    if user.role != "Admin":
        raise click.ClickException(
            "The account named 'admin' does not have the Admin role; no changes were made."
        )

    password = click.prompt(
        "New Admin password",
        hide_input=True,
        confirmation_prompt="Confirm new Admin password",
    )
    if len(password) < 12 or len(password) > 128:
        raise click.ClickException("The password must be between 12 and 128 characters.")
    try:
        password_matches = user.check_password(password)
    except (TypeError, ValueError):
        password_matches = False
    if password_matches:
        raise click.ClickException("Choose a password different from the current password.")

    user.set_password(password)
    try:
        db.session.commit()
    except (MongoEngineException, PyMongoError):
        db.session.rollback()
        raise click.ClickException(
            "Could not save the new Admin password. Check MongoDB connectivity."
        ) from None
    click.echo("Admin password updated. Sign in using the new password.")


@app.route("/logout", methods=["POST"])
@login_required
def logout():
    logout_user()
    session.pop("credential_fingerprint", None)
    return redirect(url_for("login"))


@app.route("/employees")
@roles_required("Admin", "HR", "Manager")
def employees():
    query = Employee.query.order_by("full_name")
    if current_user.role == "Manager" and current_user.employee_id:
        query = query.filter_by(manager_id=current_user.employee_id)
    term = request.args.get("q", "").strip()
    if term:
        folded_term = term.casefold()
        query = [
            employee for employee in query.all()
            if folded_term in employee.full_name.casefold()
            or folded_term in employee.employee_code.casefold()
        ]
        return render_template("employees.html", employees=query)
    return render_template("employees.html", employees=query.all())


@app.route("/employees/new", methods=["GET", "POST"])
@roles_required("Admin", "HR")
def employee_new():
    departments = Department.query.order_by(Department.name).all()
    managers = Employee.query.filter_by(active=True).order_by(Employee.full_name).all()
    if request.method == "POST":
        try:
            name = request.form.get("full_name", "").strip()
            employee_code = request.form.get("employee_code", "").strip()
            email = request.form.get("email", "").strip().lower()
            if not employee_code or len(employee_code) > 20 or any(not char.isprintable() for char in employee_code):
                raise ValueError("Enter a valid Employee ID (maximum 20 characters).")
            if not name or not email or "@" not in email:
                raise ValueError("Enter a full name and valid email address.")
            if Employee.query.filter_by(employee_code=employee_code).first():
                raise ValueError("That Employee ID is already in use.")
            if Employee.query.filter_by(email=email).first():
                raise ValueError("An employee with that email already exists.")
            department_id = request.form.get("department_id", type=int)
            manager_id = request.form.get("manager_id", type=int) or None
            if department_id and not db.session.get(Department, department_id):
                raise ValueError("Choose a valid department.")
            if manager_id and not db.session.get(Employee, manager_id):
                raise ValueError("Choose a valid reporting manager.")
            photo = allowed_upload("photo", {"png", "jpg", "jpeg", "webp"})
            department = db.session.get(Department, department_id)
            employee = Employee(
                employee_code=employee_code,
                full_name=name, email=email, photo_filename=photo,
                date_of_birth=parse_date(request.form.get("date_of_birth")),
                gender=request.form.get("gender"), mobile=request.form.get("mobile"),
                address=request.form.get("address"), department=department,
                designation=request.form.get("designation"), joining_date=parse_date(request.form.get("joining_date")),
                employment_type=request.form.get("employment_type"),
                manager_id=manager_id,
                bank_account=request.form.get("bank_account"), bank_name=request.form.get("bank_name"),
                emergency_contact_name=request.form.get("emergency_contact_name"),
                emergency_contact_phone=request.form.get("emergency_contact_phone"),
            )
            db.session.add(employee)
            db.session.flush()
            username = request.form.get("username", "").strip()
            password = request.form.get("password", "")
            if username or password:
                if not username or len(password) < 12:
                    raise ValueError("Set both a login username and a password of at least 12 characters.")
                if User.query.filter_by(username=username).first():
                    raise ValueError("That login username is already in use.")
                account_role = request.form.get("account_role", "Employee")
                if account_role not in ("Employee", "Manager"):
                    raise ValueError("Choose Employee or Manager for the linked login.")
                user = User(username=username, role=account_role, employee_id=employee.id)
                user.set_password(password)
                db.session.add(user)
            db.session.commit()
            flash(f"Employee profile created for {employee.full_name}.", "success")
            return redirect(url_for("employee_profile", employee_id=employee.id))
        except (ValueError, TypeError) as exc:
            db.session.rollback()
            flash(str(exc), "danger")
    return render_template("employee_form.html", employee=None, departments=departments, managers=managers)


@app.route("/employees/<int:employee_id>")
@login_required
def employee_profile(employee_id):
    employee = db.get_or_404(Employee, employee_id)
    if current_user.role == "Employee" and current_user.employee_id != employee.id:
        abort(403)
    if current_user.role == "Manager" and employee.manager_id != current_user.employee_id:
        abort(403)
    can_manage = current_user.role in ("Admin", "HR")
    can_view_payroll = can_manage or (
        current_user.role == "Employee" and current_user.employee_id == employee.id
    )
    can_view_exit_documents = can_manage or (
        current_user.role == "Employee" and current_user.employee_id == employee.id
    )
    salaries = employee.salaries if can_view_payroll else []
    termination = TerminationRecord.query.filter_by(employee_id=employee.id).order_by(
        "-termination_date", "-id",
    ).first()
    return render_template(
        "employee_profile.html", employee=employee, can_manage=can_manage,
        can_view_payroll=can_view_payroll,
        can_view_exit_documents=can_view_exit_documents,
        termination=termination,
        salaries=sorted(salaries, key=lambda row: row.month, reverse=True)[:6],
        attendance=Attendance.query.filter_by(employee_id=employee.id).order_by("-work_date").limit(10).all(),
        leaves=LeaveRequest.query.filter_by(employee_id=employee.id).order_by("-created_at").limit(10).all(),
    )


@app.route("/employee-photos/<int:employee_id>")
@login_required
def employee_photo(employee_id):
    employee = db.get_or_404(Employee, employee_id)
    if current_user.role == "Employee" and current_user.employee_id != employee.id:
        abort(403)
    if current_user.role == "Manager" and employee.manager_id != current_user.employee_id:
        abort(403)
    if not employee.photo_filename:
        abort(404)
    return send_from_directory(app.config["UPLOAD_FOLDER"], employee.photo_filename)


@app.route("/employees/<int:employee_id>/edit", methods=["GET", "POST"])
@roles_required("Admin", "HR")
def employee_edit(employee_id):
    employee = db.get_or_404(Employee, employee_id)
    if request.method == "POST":
        try:
            employee_code = request.form.get("employee_code", "").strip()
            email = request.form.get("email", "").strip().lower()
            duplicate_code = Employee.query.filter_by(
                employee_code=employee_code,
            ).filter(id__ne=employee.id).first()
            duplicate = Employee.query.filter_by(email=email).filter(
                id__ne=employee.id,
            ).first()
            if not employee_code or len(employee_code) > 20 or any(not char.isprintable() for char in employee_code):
                raise ValueError("Enter a valid Employee ID (maximum 20 characters).")
            if duplicate_code:
                raise ValueError("That Employee ID is already in use.")
            if not request.form.get("full_name", "").strip() or "@" not in email or duplicate:
                raise ValueError("Enter a name and a unique, valid email address.")
            department_id = request.form.get("department_id", type=int) or None
            manager_id = request.form.get("manager_id", type=int) or None
            if department_id and not db.session.get(Department, department_id):
                raise ValueError("Choose a valid department.")
            if manager_id and (manager_id == employee.id or not db.session.get(Employee, manager_id)):
                raise ValueError("Choose a valid reporting manager other than this employee.")
            employee.full_name = request.form.get("full_name").strip()
            employee.employee_code = employee_code
            employee.email = email
            employee.date_of_birth = parse_date(request.form.get("date_of_birth"))
            employee.gender = request.form.get("gender")
            employee.mobile = request.form.get("mobile")
            employee.address = request.form.get("address")
            employee.department_id = department_id
            employee.designation = request.form.get("designation")
            employee.joining_date = parse_date(request.form.get("joining_date"))
            employee.employment_type = request.form.get("employment_type")
            employee.manager_id = manager_id
            employee.bank_account = request.form.get("bank_account")
            employee.bank_name = request.form.get("bank_name")
            employee.emergency_contact_name = request.form.get("emergency_contact_name")
            employee.emergency_contact_phone = request.form.get("emergency_contact_phone")
            new_photo = allowed_upload("photo", {"png", "jpg", "jpeg", "webp"})
            if new_photo:
                employee.photo_filename = new_photo
            db.session.commit()
            flash("Employee profile updated.", "success")
            return redirect(url_for("employee_profile", employee_id=employee.id))
        except ValueError as exc:
            db.session.rollback()
            flash(str(exc), "danger")
    return render_template(
        "employee_form.html", employee=employee,
        departments=Department.query.order_by(Department.name).all(),
        managers=Employee.query.filter_by(active=True).filter(
            id__ne=employee.id,
        ).all(),
    )


@app.route("/employees/<int:employee_id>/terminate", methods=["GET", "POST"])
@roles_required("Admin", "HR")
def employee_terminate(employee_id):
    employee = db.get_or_404(Employee, employee_id)
    if not employee.active:
        flash("This employee is already inactive.", "warning")
        return redirect(url_for("employee_profile", employee_id=employee.id))
    if employee.joining_date and employee.joining_date > date.today():
        flash(
            "Exit details cannot be entered because the employee's joining date is in the future. "
            "Correct the joining date in the employee profile if it was entered incorrectly.",
            "warning",
        )
        return redirect(url_for("employee_profile", employee_id=employee.id))

    latest_salary = Salary.query.filter_by(employee_id=employee.id).order_by(
        "-month", "-id",
    ).first()
    if request.method == "POST":
        created_files = []
        try:
            if request.form.get("confirm_termination") != "yes":
                raise ValueError("Confirm termination before continuing.")
            reason = request.form.get("termination_reason", "").strip()
            if not reason:
                raise ValueError("Enter a termination reason.")
            last_working_date = parse_date(request.form.get("last_working_date", ""))
            if not last_working_date:
                raise ValueError("Enter the last working date.")
            date_of_relieving = parse_date(request.form.get("date_of_relieving", "")) or last_working_date
            if employee.joining_date and last_working_date < employee.joining_date:
                raise ValueError("The last working date cannot be before the joining date.")
            if last_working_date > date.today():
                raise ValueError("The last working date cannot be in the future.")
            if date_of_relieving < last_working_date or date_of_relieving > date.today():
                raise ValueError("The relieving date must be on or after the last working date and cannot be in the future.")

            clearance_statuses = {
                field: request.form.get(field, "Pending")
                for field in CLEARANCE_FIELDS
            }
            if any(value not in ("Pending", "Cleared") for value in clearance_statuses.values()):
                raise ValueError("Choose Pending or Cleared for each clearance item.")
            clearance_notes = request.form.get("clearance_notes", "").strip()
            if len(clearance_notes) > 2000:
                raise ValueError("Clearance notes cannot exceed 2000 characters.")

            payment_status = request.form.get("payment_status", "Pending")
            if payment_status not in ("Pending", "Paid"):
                raise ValueError("Choose a valid settlement payment status.")
            payment_mode = request.form.get("payment_mode", "").strip() or None
            payment_date = parse_date(request.form.get("payment_date", ""))
            if payment_status == "Paid" and (not payment_mode or not payment_date):
                raise ValueError("For a paid settlement, enter the payment mode and payment date.")

            last_month_salary = whole_money_value("last_month_salary")
            leave_encashment = whole_money_value("leave_encashment")
            other_earnings = whole_money_value("other_earnings")
            deductions = whole_money_value("settlement_deductions")
            gross_amount = last_month_salary + leave_encashment + other_earnings
            settlement_amount = (gross_amount - deductions).quantize(Decimal("0.01"))
            if settlement_amount < 0:
                raise ValueError("Settlement deductions cannot exceed gross amount payable.")

            termination = TerminationRecord(
                employee_id=employee.id,
                termination_reason=reason,
                last_working_date=last_working_date,
                date_of_relieving=date_of_relieving,
                last_month_salary=last_month_salary,
                leave_encashment=leave_encashment,
                other_earnings=other_earnings,
                deductions=deductions,
                settlement_amount=settlement_amount,
                payment_status=payment_status,
                payment_mode=payment_mode,
                payment_date=payment_date,
                reference_number=(
                    f"FG/HR/FNF/{financial_year_label(date.today())}/"
                    f"{secrets.token_hex(4).upper()}"
                ),
                terminated_by_user_id=current_user.id,
                document_generation_status="Draft",
            )
            db.session.add(termination)
            db.session.flush()
            clearance = EmployeeClearance(
                termination=termination,
                employee=employee,
                **clearance_statuses,
                notes=clearance_notes or None,
                reviewed_by_user_id=current_user.id,
            )
            db.session.add(clearance)

            pdf_data = {
                kind: build_termination_pdf(termination, kind, "Draft")
                for kind in ("settlement", "experience", "clearance")
            }
            base_folder = app.config["TERMINATION_FOLDER"]
            for kind, content in pdf_data.items():
                relative_path = f"{termination.id}/{kind}.pdf"
                absolute_path = os.path.join(base_folder, relative_path)
                os.makedirs(os.path.dirname(absolute_path), exist_ok=True)
                created_files.append(absolute_path)
                with open(absolute_path, "wb") as pdf_file:
                    pdf_file.write(content)
                db.session.add(TerminationDocument(
                    termination_id=termination.id,
                    employee_id=employee.id,
                    document_type=kind,
                    file_path=relative_path,
                    status="Draft",
                    generated_by_user_id=current_user.id,
                ))

            db.session.add(TerminationAudit(
                termination_id=termination.id,
                actor_user_id=current_user.id,
                action="terminated",
                details=f"Employee deactivated; settlement status {payment_status}; three draft PDFs generated.",
            ))
            db.session.add(TerminationAudit(
                termination_id=termination.id,
                actor_user_id=current_user.id,
                action="documents_generated",
                details="Settlement, experience, and employee clearance PDFs generated as drafts.",
            ))
            employee.active = False
            if employee.user:
                employee.user.active = False
            db.session.commit()
        except (ValueError, TypeError) as exc:
            db.session.rollback()
            for path in created_files:
                if os.path.exists(path):
                    os.remove(path)
            flash(str(exc), "danger")
            return render_template(
                "termination_form.html", employee=employee, latest_salary=latest_salary,
                form_data=request.form,
            )
        except (OSError, MongoEngineException, PyMongoError):
            db.session.rollback()
            for path in created_files:
                if os.path.exists(path):
                    os.remove(path)
            app.logger.exception("Unable to complete employee termination and document generation.")
            flash("Termination could not be completed. No employee status change was saved; check the server log.", "danger")
            return render_template(
                "termination_form.html", employee=employee, latest_salary=latest_salary,
                form_data=request.form,
            )

        flash("Employee deactivated and three draft exit certificates generated.", "success")
        return redirect(url_for("employee_profile", employee_id=employee.id))

    return render_template(
        "termination_form.html", employee=employee, latest_salary=latest_salary,
        form_data={},
    )


def can_view_termination(termination):
    return current_user.role in ("Admin", "HR") or (
        current_user.role == "Employee" and current_user.employee_id == termination.employee_id
    )


def is_employee_clearance_complete(clearance):
    return clearance is not None and all(
        getattr(clearance, field) == "Cleared" for field in CLEARANCE_FIELDS
    )


@app.route("/employees/<int:employee_id>/termination-documents")
@login_required
def employee_termination_documents(employee_id):
    employee = db.get_or_404(Employee, employee_id)
    termination = TerminationRecord.query.filter_by(employee_id=employee.id).order_by(
        "-termination_date", "-id",
    ).first()
    if not termination:
        abort(404)
    if not can_view_termination(termination):
        abort(403)
    return render_template(
        "termination_documents.html",
        employee=employee,
        termination=termination,
        can_manage=current_user.role in ("Admin", "HR"),
        clearance=termination.clearance,
        clearance_labels=CLEARANCE_LABELS,
        clearance_statuses={
            field: getattr(termination.clearance, field) if termination.clearance else "Pending"
            for field in CLEARANCE_FIELDS
        },
        clearance_complete=is_employee_clearance_complete(termination.clearance),
    )


@app.route("/terminations/<int:termination_id>/clearance", methods=["POST"])
@roles_required("Admin", "HR")
def termination_update_clearance(termination_id):
    termination = db.get_or_404(TerminationRecord, termination_id)
    clearance = termination.clearance
    created_paths = []
    previous_paths = []
    try:
        if request.form.get("confirm_clearances") != "yes":
            raise ValueError("Confirm that the clearance checklist reflects verified department responses.")
        values = {field: request.form.get(field, "") for field in CLEARANCE_FIELDS}
        if any(value not in ("Pending", "Cleared") for value in values.values()):
            raise ValueError("Choose Pending or Cleared for each clearance item.")
        notes = request.form.get("notes", "").strip()
        if len(notes) > 2000:
            raise ValueError("Clearance notes cannot exceed 2000 characters.")

        if clearance is None:
            clearance = EmployeeClearance(
                termination=termination,
                employee=termination.employee,
                reviewed_by_user_id=current_user.id,
                **values,
            )
            db.session.add(clearance)
        else:
            for field, value in values.items():
                setattr(clearance, field, value)
        clearance.notes = notes or None
        clearance.reviewed_by_user_id = current_user.id
        clearance.reviewed_at = datetime.now(timezone.utc)

        if not any(document.document_type == "clearance" for document in termination.documents):
            db.session.add(TerminationDocument(
                termination=termination,
                employee=termination.employee,
                document_type="clearance",
                file_path=f"{termination.id}/clearance-to-generate.pdf",
                status="Draft",
                generated_by_user_id=current_user.id,
            ))

        termination.document_generation_status = "Draft"
        created_paths, previous_paths = replace_termination_pdfs(
            termination, "Draft", current_user,
        )
        db.session.add(TerminationAudit(
            termination_id=termination.id,
            actor_user_id=current_user.id,
            action="clearance_updated",
            details="Employee clearance checklist updated; exit certificates regenerated as drafts.",
        ))
        db.session.commit()
    except (OSError, MongoEngineException, PyMongoError, ValueError):
        db.session.rollback()
        remove_old_termination_pdfs(created_paths)
        app.logger.exception("Unable to update employee clearance for termination_id=%s.", termination.id)
        flash("Clearance could not be saved. Check the checklist and server log.", "danger")
    else:
        remove_old_termination_pdfs(previous_paths)
        flash("Clearance checklist saved and certificates regenerated as drafts.", "success")
    return redirect(url_for("employee_termination_documents", employee_id=termination.employee_id))


@app.route("/termination-documents/<int:document_id>/preview")
@login_required
def termination_document_preview(document_id):
    document = db.get_or_404(TerminationDocument, document_id)
    if not can_view_termination(document.termination):
        abort(403)
    return send_from_directory(
        app.config["TERMINATION_FOLDER"], document.file_path,
        mimetype="application/pdf", as_attachment=False,
    )


@app.route("/termination-documents/<int:document_id>/download")
@login_required
def termination_document_download(document_id):
    document = db.get_or_404(TerminationDocument, document_id)
    if not can_view_termination(document.termination):
        abort(403)
    employee_code = secure_filename(document.employee.employee_code)
    names = {
        "settlement": "Full-and-Final-Settlement",
        "experience": "Experience-Certificate",
        "clearance": "Employee-Clearance-Certificate",
        "relieving": "Relieving-Certificate",
    }
    return send_from_directory(
        app.config["TERMINATION_FOLDER"], document.file_path,
        mimetype="application/pdf", as_attachment=True,
        download_name=f"{names[document.document_type]}-{employee_code}.pdf",
    )


@app.route("/employees/<int:employee_id>/termination-documents.zip")
@login_required
def termination_documents_zip(employee_id):
    employee = db.get_or_404(Employee, employee_id)
    termination = TerminationRecord.query.filter_by(employee_id=employee.id).order_by(
        "-termination_date", "-id",
    ).first()
    if not termination:
        abort(404)
    if not can_view_termination(termination):
        abort(403)
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for document in termination.documents:
            if not os.path.isfile(os.path.join(app.config["TERMINATION_FOLDER"], document.file_path)):
                app.logger.error("Termination PDF is missing: document_id=%s", document.id)
                abort(404)
            names = {
                "settlement": "Full-and-Final-Settlement",
                "experience": "Experience-Certificate",
                "clearance": "Employee-Clearance-Certificate",
                "relieving": "Relieving-Certificate",
            }
            archive.write(
                os.path.join(app.config["TERMINATION_FOLDER"], document.file_path),
                f"{names[document.document_type]}-{secure_filename(employee.employee_code)}.pdf",
            )
    output.seek(0)
    return send_file(
        output, mimetype="application/zip", as_attachment=True,
        download_name=f"Termination-Documents-{secure_filename(employee.employee_code)}.zip",
    )


def replace_termination_pdfs(termination, status, actor):
    documents = {document.document_type: document for document in termination.documents}
    required_types = ("settlement", "experience", "clearance")
    if any(kind not in documents for kind in required_types):
        raise ValueError("All three termination documents must exist before approval or regeneration.")
    document_types = tuple(
        kind for kind in ("settlement", "experience", "clearance", "relieving")
        if kind in documents
    )
    rendered = {
        kind: build_termination_pdf(termination, kind, status)
        for kind in document_types
    }
    staged_paths = []
    created_paths = []
    new_relative_paths = {}
    previous_paths = [
        os.path.join(app.config["TERMINATION_FOLDER"], document.file_path)
        for document in documents.values()
    ]
    folder = app.config["TERMINATION_FOLDER"]
    try:
        for kind, content in rendered.items():
            versioned_path = f"{termination.id}/{kind}-{secrets.token_hex(8)}.pdf"
            new_relative_paths[kind] = versioned_path
            path = os.path.join(folder, versioned_path)
            os.makedirs(os.path.dirname(path), exist_ok=True)
            temporary_path = f"{path}.{secrets.token_hex(8)}.tmp"
            staged_paths.append((temporary_path, path))
            with open(temporary_path, "wb") as pdf_file:
                pdf_file.write(content)
        for temporary_path, path in staged_paths:
            os.replace(temporary_path, path)
            created_paths.append(path)
    except OSError:
        for temporary_path, path in staged_paths:
            if os.path.exists(temporary_path):
                try:
                    os.remove(temporary_path)
                except OSError:
                    app.logger.exception("Unable to remove staged termination PDF: %s", temporary_path)
            if path in created_paths and os.path.exists(path):
                try:
                    os.remove(path)
                except OSError:
                    app.logger.exception("Unable to remove uncommitted termination PDF: %s", path)
        raise

    now = datetime.now(timezone.utc)
    for kind in document_types:
        document = documents[kind]
        document.file_path = new_relative_paths[kind]
        document.status = status
        document.generated_at = now
        document.generated_by_user_id = actor.id
    termination.document_generation_status = status
    return created_paths, previous_paths


def remove_old_termination_pdfs(paths):
    for path in paths:
        try:
            if os.path.isfile(path):
                os.remove(path)
        except OSError:
            app.logger.exception("Unable to remove superseded termination PDF: %s", path)


def replace_available_termination_pdfs(termination, status, actor):
    documents = {document.document_type: document for document in termination.documents}
    document_types = tuple(
        kind for kind in ("settlement", "experience", "clearance", "relieving")
        if kind in documents
    )
    if not document_types:
        termination.document_generation_status = status
        return [], []

    rendered = {
        kind: build_termination_pdf(termination, kind, status)
        for kind in document_types
    }
    staged_paths = []
    created_paths = []
    new_relative_paths = {}
    previous_paths = [
        os.path.join(app.config["TERMINATION_FOLDER"], documents[kind].file_path)
        for kind in document_types
    ]
    folder = app.config["TERMINATION_FOLDER"]
    try:
        for kind, content in rendered.items():
            relative_path = f"{termination.id}/{kind}-{secrets.token_hex(8)}.pdf"
            new_relative_paths[kind] = relative_path
            path = os.path.join(folder, relative_path)
            os.makedirs(os.path.dirname(path), exist_ok=True)
            temporary_path = f"{path}.{secrets.token_hex(8)}.tmp"
            staged_paths.append((temporary_path, path))
            with open(temporary_path, "wb") as pdf_file:
                pdf_file.write(content)
        for temporary_path, path in staged_paths:
            os.replace(temporary_path, path)
            created_paths.append(path)
    except OSError:
        for temporary_path, path in staged_paths:
            if os.path.exists(temporary_path):
                try:
                    os.remove(temporary_path)
                except OSError:
                    app.logger.exception(
                        "Unable to remove staged termination PDF: %s",
                        temporary_path,
                    )
            if path in created_paths and os.path.exists(path):
                try:
                    os.remove(path)
                except OSError:
                    app.logger.exception(
                        "Unable to remove uncommitted termination PDF: %s",
                        path,
                    )
        raise

    now = datetime.now(timezone.utc)
    for kind in document_types:
        document = documents[kind]
        document.file_path = new_relative_paths[kind]
        document.status = status
        document.generated_at = now
        document.generated_by_user_id = actor.id
    termination.document_generation_status = status
    return created_paths, previous_paths


@app.route("/terminations/<int:termination_id>/regenerate", methods=["POST"])
@roles_required("Admin", "HR")
def termination_regenerate(termination_id):
    termination = db.get_or_404(TerminationRecord, termination_id)
    created_paths = []
    previous_paths = []
    try:
        created_paths, previous_paths = replace_termination_pdfs(
            termination, termination.document_generation_status, current_user,
        )
        db.session.add(TerminationAudit(
            termination_id=termination.id, actor_user_id=current_user.id,
            action="documents_regenerated",
            details=f"All exit PDFs regenerated with status {termination.document_generation_status}.",
        ))
        db.session.commit()
    except (OSError, MongoEngineException, PyMongoError, ValueError):
        db.session.rollback()
        remove_old_termination_pdfs(created_paths)
        app.logger.exception("Unable to regenerate exit documents for termination_id=%s.", termination.id)
        flash("Documents could not be regenerated. Check the server log.", "danger")
    else:
        remove_old_termination_pdfs(previous_paths)
        flash("All three exit documents were regenerated.", "success")
    return redirect(url_for("employee_profile", employee_id=termination.employee_id))


@app.route("/terminations/<int:termination_id>/approve", methods=["POST"])
@roles_required("Admin", "HR")
def termination_approve(termination_id):
    termination = db.get_or_404(TerminationRecord, termination_id)
    if termination.document_generation_status == "Approved":
        flash("These exit documents are already approved.", "info")
        return redirect(url_for("employee_termination_documents", employee_id=termination.employee_id))
    if not is_employee_clearance_complete(termination.clearance):
        flash("All employee clearance items must be marked Cleared before certificates can be approved.", "warning")
        return redirect(url_for("employee_termination_documents", employee_id=termination.employee_id))
    created_paths = []
    previous_paths = []
    try:
        created_paths, previous_paths = replace_termination_pdfs(
            termination, "Approved", current_user,
        )
        db.session.add(TerminationAudit(
            termination_id=termination.id, actor_user_id=current_user.id,
            action="documents_approved",
            details="All three exit PDFs approved and regenerated without draft marking.",
        ))
        db.session.commit()
    except (OSError, MongoEngineException, PyMongoError, ValueError):
        db.session.rollback()
        remove_old_termination_pdfs(created_paths)
        app.logger.exception("Unable to approve exit documents for termination_id=%s.", termination.id)
        flash("Documents could not be approved. Check the server log.", "danger")
    else:
        remove_old_termination_pdfs(previous_paths)
        flash("All three exit documents are approved.", "success")
    return redirect(url_for("employee_termination_documents", employee_id=termination.employee_id))


@app.route("/salaries", methods=["GET", "POST"])
@roles_required("Admin", "HR")
def salaries():
    if request.method == "POST":
        try:
            employee = db.get_or_404(Employee, request.form.get("employee_id", type=int))
            month = request.form.get("month", "")
            try:
                parsed_month = datetime.strptime(month, "%Y-%m")
            except ValueError as exc:
                raise ValueError("Choose a valid salary month.") from exc
            if parsed_month.strftime("%Y-%m") != month:
                raise ValueError("Choose a valid salary month.")
            payment_status = request.form.get("payment_status", "Pending")
            if payment_status not in ("Pending", "Paid"):
                raise ValueError("Choose a valid payment status.")
            row = Salary.query.filter_by(employee_id=employee.id, month=month).first()
            if row is None:
                row = Salary(employee_id=employee.id, month=month)
                db.session.add(row)
            row.basic = money_value("basic")
            row.hra = money_value("hra")
            row.allowances = money_value("allowances")
            row.bonuses = money_value("bonuses")
            row.deductions = money_value("deductions")
            row.pf = money_value("pf")
            row.professional_tax = money_value("professional_tax")
            row.net_salary = row.basic + row.hra + row.allowances + row.bonuses - row.deductions - row.pf - row.professional_tax
            if row.net_salary < 0:
                raise ValueError("Deductions cannot exceed total earnings.")
            row.payment_status = payment_status
            row.payment_date = parse_date(request.form.get("payment_date"))
            db.session.commit()
            flash("Salary record saved and net salary calculated.", "success")
            return redirect(url_for("salaries"))
        except (ValueError, TypeError) as exc:
            db.session.rollback()
            flash(str(exc), "danger")
    rows = sorted(
        Salary.query.all(),
        key=lambda row: (
            row.month,
            row.employee.full_name if row.employee else "",
        ),
        reverse=True,
    )
    return render_template("salaries.html", rows=rows, employees=Employee.query.filter_by(active=True).order_by(Employee.full_name).all())


@app.route("/payslips/<int:salary_id>")
@login_required
def payslip(salary_id):
    salary = db.get_or_404(Salary, salary_id)
    if current_user.role not in ("Admin", "HR") and not (
        current_user.role == "Employee" and current_user.employee_id == salary.employee_id
    ):
        abort(403)
    slip = Payslip.query.filter_by(salary_id=salary.id).first()
    if not slip:
        slip = Payslip(salary_id=salary.id)
        db.session.add(slip)
        db.session.commit()
    return render_template("payslip.html", salary=salary, slip=slip)


@app.route("/payslips/<int:salary_id>/pdf")
@login_required
def payslip_pdf(salary_id):
    salary = db.get_or_404(Salary, salary_id)
    if current_user.role not in ("Admin", "HR") and not (
        current_user.role == "Employee" and current_user.employee_id == salary.employee_id
    ):
        abort(403)
    slip = Payslip.query.filter_by(salary_id=salary.id).first()
    if not slip:
        slip = Payslip(salary_id=salary.id)
        db.session.add(slip)
        db.session.commit()
    output = io.BytesIO()
    doc = SimpleDocTemplate(output, pagesize=A4, rightMargin=42, leftMargin=42, topMargin=42, bottomMargin=42)
    styles = getSampleStyleSheet()
    data = [
        ["FU-GLIDE Innovation Intelligence Network", ""],
        ["PAYSLIP", f"Pay period: {salary.month}"],
        ["Employee", salary.employee.full_name],
        ["Employee ID", salary.employee.employee_code],
        ["Department", salary.employee.department.name if salary.employee.department else "-"],
        ["Designation", salary.employee.designation or "-"],
        ["Basic salary", f"INR {salary.basic:,.2f}"],
        ["HRA", f"INR {salary.hra:,.2f}"],
        ["Allowances", f"INR {salary.allowances:,.2f}"],
        ["Bonuses", f"INR {salary.bonuses:,.2f}"],
        ["Other deductions", f"INR {salary.deductions:,.2f}"],
        ["PF", f"INR {salary.pf:,.2f}"],
        ["Professional tax", f"INR {salary.professional_tax:,.2f}"],
        ["NET SALARY", f"INR {salary.net_salary:,.2f}"],
        ["Payment date", salary.payment_date.strftime("%d %b %Y") if salary.payment_date else "Pending"],
    ]
    table = Table(data, colWidths=[220, 270])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#30226b")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
        ("FONTNAME", (0, 13), (-1, 13), "Helvetica-Bold"),
        ("BACKGROUND", (0, 13), (-1, 13), colors.HexColor("#eeeaff")),
        ("GRID", (0, 1), (-1, -1), 0.3, colors.HexColor("#d8d5e5")),
        ("PADDING", (0, 0), (-1, -1), 9),
    ]))
    doc.build([Paragraph("Monthly payslip", styles["Title"]), Spacer(1, 18), table])
    output.seek(0)
    return send_file(output, mimetype="application/pdf", as_attachment=True, download_name=f"payslip-{salary.month}-{salary.employee.employee_code}.pdf")


@app.route("/attendance", methods=["GET", "POST"])
@roles_required("Admin", "HR", "Manager")
def attendance():
    if request.method == "POST":
        try:
            employee_id = request.form.get("employee_id", type=int)
            day = parse_date(request.form.get("work_date"))
            status = request.form.get("status")
            employee = db.get_or_404(Employee, employee_id)
            if current_user.role == "Manager" and employee.manager_id != current_user.employee_id:
                abort(403)
            if not day or status not in ATTENDANCE_STATUSES:
                raise ValueError("Choose a valid date and attendance status.")
            row = Attendance.query.filter_by(employee_id=employee.id, work_date=day).first()
            if row is None:
                row = Attendance(employee_id=employee.id, work_date=day)
                db.session.add(row)
            row.status = status
            row.check_in = datetime.strptime(request.form["check_in"], "%H:%M").time() if request.form.get("check_in") else None
            row.check_out = datetime.strptime(request.form["check_out"], "%H:%M").time() if request.form.get("check_out") else None
            db.session.commit()
            flash("Attendance saved.", "success")
            return redirect(url_for("attendance"))
        except ValueError as exc:
            db.session.rollback()
            flash(str(exc), "danger")
    selected_month = request.args.get("month", date.today().strftime("%Y-%m"))
    try:
        month_start = datetime.strptime(selected_month, "%Y-%m").date().replace(day=1)
    except ValueError:
        selected_month = date.today().strftime("%Y-%m")
        month_start = date.today().replace(day=1)
    next_month_year = month_start.year + (1 if month_start.month == 12 else 0)
    next_month_number = 1 if month_start.month == 12 else month_start.month + 1
    month_end = date(next_month_year, next_month_number, 1)
    rows = Attendance.query.filter(
        work_date__gte=month_start,
        work_date__lt=month_end,
    ).order_by("-work_date").all()
    calendar_days = calendar.monthcalendar(month_start.year, month_start.month)
    daily_counts = {}
    for row in rows:
        daily_counts[row.work_date.day] = daily_counts.get(row.work_date.day, 0) + 1
    if current_user.role == "Manager" and current_user.employee_id:
        rows = [row for row in rows if row.employee.manager_id == current_user.employee_id]
        staff = Employee.query.filter_by(manager_id=current_user.employee_id, active=True).all()
    else:
        staff = Employee.query.filter_by(active=True).order_by(Employee.full_name).all()
    return render_template(
        "attendance.html", rows=rows, employees=staff, statuses=ATTENDANCE_STATUSES,
        selected_month=selected_month, calendar_days=calendar_days,
        daily_counts=daily_counts,
    )


@app.route("/leaves", methods=["GET", "POST"])
@login_required
def leaves():
    if request.method == "POST":
        if current_user.role not in ("Employee", "Manager", "Admin", "HR"):
            abort(403)
        try:
            employee_id = current_user.employee_id if current_user.role in ("Employee", "Manager") else request.form.get("employee_id", type=int)
            employee = db.get_or_404(Employee, employee_id)
            start = parse_date(request.form.get("start_date"))
            end = parse_date(request.form.get("end_date"))
            leave_type = request.form.get("leave_type")
            reason = request.form.get("reason", "").strip()
            if not start or not end or end < start or leave_type not in LEAVE_TYPES or not reason:
                raise ValueError("Check the leave type, dates, and reason.")
            document = allowed_upload("document", {"pdf", "png", "jpg", "jpeg"})
            manager_approval_needed = bool(employee.manager_id)
            leave = LeaveRequest(
                employee_id=employee.id, leave_type=leave_type, start_date=start, end_date=end,
                days=(end - start).days + 1, reason=reason, document_filename=document,
                status="Pending Manager" if manager_approval_needed else "Pending HR",
            )
            db.session.add(leave)
            db.session.commit()
            flash("Leave request submitted for approval.", "success")
            return redirect(url_for("leaves"))
        except (ValueError, TypeError) as exc:
            db.session.rollback()
            flash(str(exc), "danger")
    query = LeaveRequest.query.order_by("-created_at")
    if current_user.role == "Employee":
        query = query.filter_by(employee_id=current_user.employee_id)
    elif current_user.role == "Manager" and current_user.employee_id:
        rows = [
            row for row in query.all()
            if row.employee_id == current_user.employee_id
            or (row.employee and row.employee.manager_id == current_user.employee_id)
        ]
    else:
        rows = query.all()
    if current_user.role == "Employee":
        rows = query.all()
    manageable = [
        row for row in rows
        if (current_user.role == "Manager" and row.status == "Pending Manager")
        or (current_user.role in ("Admin", "HR") and row.status == "Pending HR")
    ]
    return render_template(
        "leaves.html", rows=rows, manageable=manageable,
        employees=Employee.query.filter_by(active=True).order_by(Employee.full_name).all(),
        leave_types=LEAVE_TYPES,
    )


@app.route("/leaves/<int:leave_id>/decision", methods=["POST"])
@roles_required("Admin", "HR", "Manager")
def leave_decision(leave_id):
    leave = db.get_or_404(LeaveRequest, leave_id)
    decision = request.form.get("decision")
    if decision not in ("Approved", "Rejected"):
        abort(400)
    if current_user.role == "Manager":
        if leave.status != "Pending Manager" or leave.employee.manager_id != current_user.employee_id:
            abort(403)
        leave.manager_comment = request.form.get("comment", "").strip()
        leave.status = "Pending HR" if decision == "Approved" else "Rejected"
    elif current_user.role in ("Admin", "HR"):
        if leave.status != "Pending HR":
            abort(409)
        leave.hr_comment = request.form.get("comment", "").strip()
        leave.status = decision
    db.session.add(LeaveApproval(
        leave_request_id=leave.id, user_id=current_user.id,
        decision=decision, comment=request.form.get("comment", "").strip(),
    ))
    db.session.commit()
    flash(f"Leave request {decision.lower()}.", "success")
    return redirect(url_for("leaves"))


@app.route("/leave-documents/<int:leave_id>")
@login_required
def leave_document(leave_id):
    leave = db.get_or_404(LeaveRequest, leave_id)
    if current_user.role == "Employee" and leave.employee_id != current_user.employee_id:
        abort(403)
    if current_user.role == "Manager" and leave.employee_id != current_user.employee_id and leave.employee.manager_id != current_user.employee_id:
        abort(403)
    if current_user.role not in ("Admin", "HR", "Manager", "Employee"):
        abort(403)
    if not leave.document_filename:
        abort(404)
    return send_from_directory(app.config["UPLOAD_FOLDER"], leave.document_filename, as_attachment=True)


@app.route("/reports")
@roles_required("Admin", "HR")
def reports():
    report_type = request.args.get("type", "employees")
    if report_type == "salaries":
        rows = sorted(Salary.query.all(), key=lambda row: row.month, reverse=True)
        headers = ["Month", "Employee ID", "Employee", "Basic", "HRA", "Allowances", "Bonuses", "Deductions", "PF", "Tax", "Net", "Status"]
        data = [[r.month, r.employee.employee_code, r.employee.full_name, r.basic, r.hra, r.allowances, r.bonuses, r.deductions, r.pf, r.professional_tax, r.net_salary, r.payment_status] for r in rows]
    elif report_type == "attendance":
        rows = Attendance.query.order_by("-work_date").all()
        headers = ["Date", "Employee ID", "Employee", "Department", "Status", "Check-in", "Check-out"]
        data = [[r.work_date, r.employee.employee_code, r.employee.full_name, r.employee.department.name if r.employee.department else "-", r.status, r.check_in or "", r.check_out or ""] for r in rows]
    elif report_type == "leaves":
        rows = LeaveRequest.query.order_by("-created_at").all()
        headers = ["Employee ID", "Employee", "Type", "Start", "End", "Days", "Status"]
        data = [[r.employee.employee_code, r.employee.full_name, r.leave_type, r.start_date, r.end_date, r.days, r.status] for r in rows]
    elif report_type == "departments":
        rows = Department.query.order_by(Department.name).all()
        headers = ["Department", "Employee count"]
        data = [[r.name, len(r.employees)] for r in rows]
    else:
        report_type = "employees"
        rows = Employee.query.order_by(Employee.full_name).all()
        headers = ["Employee ID", "Full Name", "Email", "Department", "Designation", "Joining Date", "Employment Type", "Active"]
        data = [[r.employee_code, r.full_name, r.email, r.department.name if r.department else "-", r.designation or "-", r.joining_date or "", r.employment_type or "-", "Yes" if r.active else "No"] for r in rows]
    return render_template("reports.html", report_type=report_type, headers=headers, data=data)


@app.route("/accounts", methods=["GET", "POST"])
@roles_required("Admin")
def accounts():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        role = request.form.get("role", "")
        employee_id = request.form.get("employee_id", type=int) or None
        try:
            if len(username) < 3 or len(password) < 12:
                raise ValueError("Username must be at least 3 characters and password at least 12.")
            if role not in ("HR", "Manager", "Employee"):
                raise ValueError("Choose a valid portal role.")
            if User.query.filter_by(username=username).first():
                raise ValueError("That username is already in use.")
            if role in ("Manager", "Employee") and not employee_id:
                raise ValueError("Manager and Employee accounts must be linked to an employee profile.")
            if employee_id and not db.session.get(Employee, employee_id):
                raise ValueError("Choose a valid employee profile.")
            if employee_id and User.query.filter_by(employee_id=employee_id).first():
                raise ValueError("That employee already has a login account.")
            user = User(username=username, role=role, employee_id=employee_id)
            user.set_password(password)
            db.session.add(user)
            db.session.commit()
            flash(f"{role} login account created.", "success")
            return redirect(url_for("accounts"))
        except ValueError as exc:
            db.session.rollback()
            flash(str(exc), "danger")
    return render_template(
        "accounts.html",
        users=User.query.order_by(User.username).all(),
        employees=Employee.query.filter_by(active=True).order_by(Employee.full_name).all(),
    )


@app.route("/accounts/<int:user_id>/toggle", methods=["POST"])
@roles_required("Admin")
def account_toggle(user_id):
    user = db.get_or_404(User, user_id)
    if user.id == current_user.id:
        flash("You cannot deactivate your own account.", "danger")
    else:
        user.active = not user.active
        db.session.commit()
        flash(f"Account {user.username} is now {'active' if user.active else 'inactive'}.", "success")
    return redirect(url_for("accounts"))


@app.route("/account/settings", methods=["GET", "POST"])
@login_required
def account_settings():
    if request.method == "POST":
        new_username = request.form.get("new_username", "").strip()
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")
        try:
            if len(new_username) < 3 or len(new_username) > 80:
                raise ValueError("Your new username must be between 3 and 80 characters.")
            if new_username == current_user.username:
                raise ValueError("Choose a username different from your current username.")
            if User.query.filter_by(username=new_username).filter(
                id__ne=current_user.id,
            ).first():
                raise ValueError("That username is already in use.")
            if len(new_password) < 12 or len(new_password) > 128:
                raise ValueError("Your new password must be between 12 and 128 characters.")
            if new_password != confirm_password:
                raise ValueError("The new password and confirmation do not match.")
            if current_user.check_password(new_password):
                raise ValueError("Choose a new password different from your current password.")
            current_user.username = new_username
            current_user.set_password(new_password)
            db.session.commit()
            logout_user()
            session.pop("credential_fingerprint", None)
            flash("Credentials updated. Sign in with your new username and password.", "success")
            return redirect(url_for("login"))
        except ValueError as exc:
            db.session.rollback()
            flash(str(exc), "danger")
    return render_template(
        "account_settings.html",
        username=request.form.get("new_username", ""),
    )


@app.route("/reports/export/<report_type>/<file_type>")
@roles_required("Admin", "HR")
def export_report(report_type, file_type):
    if file_type not in ("csv", "xlsx"):
        abort(404)
    # Data is reconstructed directly from the same report queries for machine-readable output.
    rows_map = {
        "employees": ([["Employee ID", "Full Name", "Email", "Department", "Designation", "Joining Date", "Employment Type", "Active"]] + [[r.employee_code, r.full_name, r.email, r.department.name if r.department else "-", r.designation or "-", r.joining_date or "", r.employment_type or "-", "Yes" if r.active else "No"] for r in Employee.query.order_by(Employee.full_name).all()]),
        "salaries": ([["Month", "Employee ID", "Employee", "Basic", "HRA", "Allowances", "Bonuses", "Deductions", "PF", "Tax", "Net", "Status"]] + [[r.month, r.employee.employee_code, r.employee.full_name, r.basic, r.hra, r.allowances, r.bonuses, r.deductions, r.pf, r.professional_tax, r.net_salary, r.payment_status] for r in sorted(Salary.query.all(), key=lambda row: row.month, reverse=True)]),
        "attendance": ([["Date", "Employee ID", "Employee", "Department", "Status", "Check-in", "Check-out"]] + [[r.work_date, r.employee.employee_code, r.employee.full_name, r.employee.department.name if r.employee.department else "-", r.status, r.check_in or "", r.check_out or ""] for r in Attendance.query.order_by("-work_date").all()]),
        "leaves": ([["Employee ID", "Employee", "Type", "Start", "End", "Days", "Status"]] + [[r.employee.employee_code, r.employee.full_name, r.leave_type, r.start_date, r.end_date, r.days, r.status] for r in LeaveRequest.query.order_by("-created_at").all()]),
        "departments": ([["Department", "Employee count"]] + [[r.name, len(r.employees)] for r in Department.query.order_by(Department.name).all()]),
    }
    if report_type not in rows_map:
        abort(404)
    rows = rows_map[report_type]
    def safe_cell(value):
        if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
            return "'" + value
        return value

    if file_type == "csv":
        output = io.StringIO()
        writer = csv.writer(output)
        writer.writerows([[safe_cell(value) for value in row] for row in rows])
        response = make_response("\ufeff" + output.getvalue())
        response.headers["Content-Type"] = "text/csv; charset=utf-8"
        response.headers["Content-Disposition"] = f"attachment; filename={report_type}-report.csv"
        return response
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = report_type.title()[:31]
    for row in rows:
        sheet.append([
            safe_cell(value.isoformat() if hasattr(value, "isoformat") else float(value) if isinstance(value, Decimal) else value)
            for value in row
        ])
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return send_file(output, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name=f"{report_type}-report.xlsx")


@app.cli.command("init-db")
def init_db():
    """Create Atlas collections and indexes, then seed the first administrator."""
    initial_password = os.getenv("INITIAL_ADMIN_PASSWORD", "")
    if len(initial_password) < 12:
        raise ValueError("Set INITIAL_ADMIN_PASSWORD to at least 12 characters in your .env file before initializing.")
    db.create_all()
    if not Department.query.first():
        db.session.add_all([
            Department(name="People & Culture"),
            Department(name="Engineering"),
            Department(name="Operations"),
            Department(name="Finance"),
        ])
    created_admin = False
    if not User.query.filter_by(username="admin").first():
        admin = User(username="admin", role="Admin")
        admin.set_password(initial_password)
        db.session.add(admin)
        created_admin = True
    db.session.commit()
    if created_admin:
        click.echo("Created the initial Admin account.")
    else:
        click.echo("Admin account already exists; its password was not changed.")
    click.echo("HRMS MongoDB collections and indexes are ready.")


@app.errorhandler(403)
def forbidden(_error):
    message = _error.description or "You do not have permission to access this page."
    return render_template("error.html", code=403, message=message), 403


if __name__ == "__main__":
    app.run(debug=os.getenv("FLASK_DEBUG") == "1")
