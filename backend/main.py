import os
import io
import smtplib
import hmac
import uuid
from email.message import EmailMessage
from supabase import create_client
from dotenv import load_dotenv

from fastapi import FastAPI, HTTPException, Header, Response, Depends

from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, StreamingResponse
from pydantic import BaseModel
from pathlib import Path
from sqlalchemy.orm import Session as DbSession

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from database import get_db
from models import (
    User,
    Student,
    Session as MeetingSession,
    Attendance,
    PasswordResetOTP
)

import qrcode
import secrets
import hashlib
import re


from datetime import datetime, timedelta


# =========================================================
# APP
# =========================================================

app = FastAPI(title="IEEE CIS Attendance System")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# =========================================================
# PATHS
# =========================================================

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

SUPABASE_URL = os.getenv("SUPABASE_URL")
SUPABASE_SERVICE_ROLE_KEY = os.getenv("SUPABASE_SERVICE_ROLE_KEY")
SMTP_EMAIL = os.getenv("SMTP_EMAIL")
SMTP_APP_PASSWORD = os.getenv("SMTP_APP_PASSWORD")
SMTP_HOST = os.getenv("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
RESET_OTP_SECRET = os.getenv("RESET_OTP_SECRET")

supabase = create_client(SUPABASE_URL, SUPABASE_SERVICE_ROLE_KEY)

QR_BUCKET = "student-qr-codes"
def create_qr_image(qr_token: str) -> bytes:
    image = qrcode.make(qr_token)
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()
QR_FOLDER = BASE_DIR / "qr_codes"
DATA_FOLDER = BASE_DIR / "data"

QR_FOLDER.mkdir(exist_ok=True)
DATA_FOLDER.mkdir(exist_ok=True)


# =========================================================
# PASSWORD HELPERS
# =========================================================

def hash_password(password: str):
    return hashlib.sha256(password.encode()).hexdigest()


def verify_password(password: str, password_hash: str):
    return hash_password(password) == password_hash


def generate_reset_otp():
    return f"{secrets.randbelow(1000000):06d}"


def hash_reset_otp(request_id: str, otp: str):
    message = f"{request_id}:{otp}".encode()
    return hmac.new(
        RESET_OTP_SECRET.encode(),
        message,
        hashlib.sha256
    ).hexdigest()


def send_reset_email(receiver_email: str, otp: str):
    if not SMTP_EMAIL or not SMTP_APP_PASSWORD or not RESET_OTP_SECRET:
        raise RuntimeError("Email settings are incomplete.")

    message = EmailMessage()
    message["Subject"] = "CIS Attendance - Password Reset OTP"
    message["From"] = SMTP_EMAIL
    message["To"] = receiver_email

    message.set_content(
        f"""Your password reset verification code is: {otp}

This code expires in 10 minutes.

If you did not request this, please ignore this email.
"""
    )

    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
        server.starttls()
        server.login(SMTP_EMAIL, SMTP_APP_PASSWORD)
        server.send_message(message)


# =========================================================
# SAFE FILE NAME
# =========================================================

def safe_filename(name: str):
    name = re.sub(r'[<>:"/\\|?*]+', "_", str(name))
    name = re.sub(r"\s+", "_", name.strip())

    if not name:
        name = "Meeting"

    return name[:80]


# =========================================================
# SESSION EXCEL PATH
# =========================================================

def session_excel_path(session_id: str, event: str):
    filename = f"{safe_filename(event)}_{session_id}.xlsx"
    return DATA_FOLDER / filename


# =========================================================
# EXCEL REPORT HELPERS
# =========================================================

def save_session_excel(workbook, path):
    for sheet in workbook.worksheets:
        for column_cells in sheet.columns:
            max_length = 0

            for cell in column_cells:
                try:
                    max_length = max(max_length, len(str(cell.value)))
                except Exception:
                    pass

            column_letter = get_column_letter(
                column_cells[0].column
            )

            sheet.column_dimensions[column_letter].width = min(
                max(max_length + 2, 12),
                40
            )

    workbook.save(path)


def create_session_excel(session_id: str, event: str):
    path = session_excel_path(session_id, event)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Attendance"

    sheet.append([
        "Sr. No.",
        "Name",
        "Branch",
        "Section",
        "Roll No.",
        "Email",
        "Date",
        "Time",
        "Status"
    ])

    save_session_excel(workbook, path)
    workbook.close()


def generate_session_excel(db: DbSession, session):
    path = session_excel_path(
        session.session_id,
        session.event
    )

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Attendance"

    sheet.append([
        "Sr. No.",
        "Name",
        "Branch",
        "Section",
        "Roll No.",
        "Email",
        "Date",
        "Time",
        "Status"
    ])

    records = (
        db.query(Attendance)
        .filter(Attendance.session_id == session.session_id)
        .all()
    )

    for index, record in enumerate(records, start=1):
        sheet.append([
            index,
            record.name or "",
            record.branch or "",
            record.section or "",
            record.roll_no or "",
            record.email or "",
            record.date or "",
            record.time or "",
            record.status or ""
        ])

    save_session_excel(workbook, path)
    workbook.close()

    return path


# =========================================================
# REQUEST MODELS
# =========================================================

class LoginRequest(BaseModel):
    user_id: str
    password: str


class StudentCreate(BaseModel):
    name: str
    roll_no: str = ""
    section: str = ""
    branch: str = ""
    email: str = ""
    academic_year: str
    committee_role: str
    password: str


class SessionCreatorCreate(BaseModel):
    user_id: str
    name: str
    email: str
    password: str


class SessionCreate(BaseModel):
    event: str


class AttendanceRequest(BaseModel):
    session_id: str
    qr_token: str

class ForgotPasswordRequest(BaseModel):
    student_id: str


class ResetPasswordRequest(BaseModel):
    student_id: str
    request_id: str
    otp: str
    new_password: str
# =========================================================
# ACTIVE LOGIN TOKENS
# =========================================================

ACTIVE_TOKENS = {}


# =========================================================
# FIND USER
# =========================================================

def find_user(db: DbSession, user_id):
    return (
        db.query(User)
        .filter(User.user_id == str(user_id))
        .first()
    )


# =========================================================
# AUTHENTICATION
# =========================================================

def authenticate_user(db: DbSession, user_id, password):
    user = find_user(db, user_id)

    if not user:
        raise HTTPException(
            status_code=401,
            detail="Invalid User ID or Password"
        )

    if user.active != "YES":
        raise HTTPException(
            status_code=403,
            detail="This account is inactive"
        )

    if not verify_password(password, user.password_hash):
        raise HTTPException(
            status_code=401,
            detail="Invalid User ID or Password"
        )

    token = secrets.token_urlsafe(32)

    return {
        "token": token,
        "user_id": user.user_id,
        "name": user.name,
        "role": user.role
    }


# =========================================================
# GET CURRENT USER
# =========================================================

def get_current_user(authorization: str | None):
    if not authorization:
        raise HTTPException(
            status_code=401,
            detail="Login required"
        )

    if not authorization.startswith("Bearer "):
        raise HTTPException(
            status_code=401,
            detail="Invalid authorization"
        )

    token = authorization.replace("Bearer ", "", 1)
    user = ACTIVE_TOKENS.get(token)

    if not user:
        raise HTTPException(
            status_code=401,
            detail="Invalid or expired login"
        )

    return user


# =========================================================
# LOGIN
# =========================================================

@app.post("/login")
def login(data: LoginRequest, db: DbSession = Depends(get_db)):
    result = authenticate_user(
        db,
        data.user_id,
        data.password
    )

    ACTIVE_TOKENS[result["token"]] = {
        "user_id": result["user_id"],
        "name": result["name"],
        "role": result["role"]
    }

    return result


# =========================================================
# LOGOUT
# =========================================================

@app.post("/logout")
def logout(
    authorization: str | None = Header(None)
):
    if authorization:
        token = authorization.replace("Bearer ", "", 1)
        ACTIVE_TOKENS.pop(token, None)

    return {"message": "Logged out successfully"}




# =========================================================
# FORGOT PASSWORD - REQUEST OTP
# =========================================================

# =========================================================
# FORGOT PASSWORD - REQUEST OTP
# =========================================================

@app.post("/forgot-password")
def forgot_password(
    data: ForgotPasswordRequest,
    db: DbSession = Depends(get_db)
):
    user_id = data.student_id.strip().upper()

    generic_message = (
        "If the account exists, a verification code will be sent "
        "to its registered email."
    )

    user = find_user(db, user_id)

    # Do not reveal whether an account exists.
    if (
        not user
        or user.role not in ["STUDENT", "HEAD"]
        or user.active != "YES"
        or not user.email
    ):
        return {
            "message": generic_message,
            "request_id": str(uuid.uuid4())
        }

    # Students use the email stored in their Student record.
    if user.role == "STUDENT":
        student = (
            db.query(Student)
            .filter(Student.student_id == user_id)
            .first()
        )

        if not student or not student.email:
            return {
                "message": generic_message,
                "request_id": str(uuid.uuid4())
            }

        receiver_email = student.email
    else:
        receiver_email = user.email

    # Check email configuration before generating an OTP.
    if not SMTP_EMAIL or not SMTP_APP_PASSWORD or not RESET_OTP_SECRET:
        raise HTTPException(
            status_code=503,
            detail="Password reset email service is not configured."
        )

    now = datetime.now()

    # Check the latest OTP for this account.
    latest = (
        db.query(PasswordResetOTP)
        .filter(PasswordResetOTP.student_id == user_id)
        .order_by(PasswordResetOTP.created_at.desc())
        .first()
    )

    # Enforce a 60-second cooldown only for a pending OTP.
    if latest and latest.used == "NO":
        try:
            last_time = datetime.fromisoformat(latest.created_at)

            if (now - last_time).total_seconds() < 60:
                return {
                    "message": generic_message,
                    "request_id": latest.request_id
                }

        except (ValueError, TypeError):
            latest.used = "YES"
            db.commit()

    # Invalidate older unused OTPs.
    db.query(PasswordResetOTP).filter(
        PasswordResetOTP.student_id == user_id,
        PasswordResetOTP.used == "NO"
    ).update(
        {"used": "YES"},
        synchronize_session=False
    )

    request_id = str(uuid.uuid4())
    otp = generate_reset_otp()

    record = PasswordResetOTP(
        request_id=request_id,
        student_id=user_id,
        otp_hash=hash_reset_otp(request_id, otp),
        expires_at=(now + timedelta(minutes=10)).isoformat(),
        attempts=0,
        used="NO",
        created_at=now.isoformat()
    )

    # Save the OTP record.
    try:
        db.add(record)
        db.commit()

    except Exception:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail="Could not create password reset request."
        )

    # Send the email AFTER saving the OTP.
    try:
        send_reset_email(receiver_email, otp)

    except Exception:
        # IMPORTANT: invalidate the OTP if email sending fails.
        try:
            record.used = "YES"
            db.commit()
        except Exception:
            db.rollback()

        raise HTTPException(
            status_code=502,
            detail="Could not send verification email. Please try again."
        )

    return {
        "message": generic_message,
        "request_id": request_id
    }


# =========================================================
# RESET PASSWORD - VERIFY OTP
# =========================================================

@app.post("/reset-password")
def reset_password(
    data: ResetPasswordRequest,
    db: DbSession = Depends(get_db)
):
    user_id = data.student_id.strip().upper()

    if len(data.new_password) < 8:
        raise HTTPException(
            status_code=400,
            detail="Password must contain at least 8 characters."
        )

    # Find the OTP belonging to this account and request.
    record = (
        db.query(PasswordResetOTP)
        .filter(
            PasswordResetOTP.request_id == data.request_id,
            PasswordResetOTP.student_id == user_id
        )
        .first()
    )

    if not record or record.used != "NO":
        raise HTTPException(
            status_code=400,
            detail="Invalid or expired verification code."
        )

    if (record.attempts or 0) >= 5:
        record.used = "YES"
        db.commit()

        raise HTTPException(
            status_code=400,
            detail="Too many incorrect attempts. Request a new code."
        )

    # Check expiry.
    try:
        expiry = datetime.fromisoformat(record.expires_at)
    except (ValueError, TypeError):
        record.used = "YES"
        db.commit()

        raise HTTPException(
            status_code=400,
            detail="Invalid or expired verification code."
        )

    if datetime.now() > expiry:
        record.used = "YES"
        db.commit()

        raise HTTPException(
            status_code=400,
            detail="Verification code expired. Request a new code."
        )

    # Verify OTP securely.
    expected_hash = hash_reset_otp(
        record.request_id,
        data.otp.strip()
    )

    if not hmac.compare_digest(record.otp_hash, expected_hash):
        record.attempts = (record.attempts or 0) + 1

        if record.attempts >= 5:
            record.used = "YES"

        db.commit()

        raise HTTPException(
            status_code=400,
            detail="Incorrect verification code."
        )

    # Find the account.
    user = find_user(db, user_id)

    if (
        not user
        or user.role not in ["STUDENT", "HEAD"]
        or user.active != "YES"
    ):
        raise HTTPException(
            status_code=400,
            detail="Unable to reset this account."
        )

    # Only Student accounts have a Student record.
    student = None

    if user.role == "STUDENT":
        student = (
            db.query(Student)
            .filter(Student.student_id == user_id)
            .first()
        )

        if not student:
            raise HTTPException(
                status_code=400,
                detail="Unable to reset this account."
            )

    # IMPORTANT: Keep the same password hashing method as login.
    new_hash = hash_password(data.new_password)

    try:
        user.password_hash = new_hash

        if student:
            student.password_hash = new_hash

        record.used = "YES"

        db.commit()

    except Exception:
        db.rollback()

        raise HTTPException(
            status_code=500,
            detail="Could not reset password. Please try again."
        )

    # Invalidate previous login tokens.
    tokens_to_remove = [
        token
        for token, active_user in ACTIVE_TOKENS.items()
        if str(active_user["user_id"]) == user_id
    ]

    for token in tokens_to_remove:
        ACTIVE_TOKENS.pop(token, None)

    return {
        "message": "Password reset successfully. You can now log in."
    }

# =========================================================
# REGISTER STUDENT - HEAD ONLY
# =========================================================

@app.post("/students")
def register_student(
    data: StudentCreate,
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "HEAD":
        raise HTTPException(
            status_code=403,
            detail="Only Head can register students"
        )

    # Automatically generate IEEE CS Student ID
    prefix = f"CIS{datetime.now().year}"

    existing_ids = db.query(Student.student_id).filter(
        Student.student_id.like(f"{prefix}%")
    ).all()

    numbers = []

    for row in existing_ids:
        existing_id = row[0]
        suffix = existing_id[len(prefix):]

        if suffix.isdigit():
            numbers.append(int(suffix))

    next_number = max(numbers, default=0) + 1
    student_id = f"{prefix}{next_number:03d}"

    # Ensure the generated ID is not already used
    while (
        db.query(Student).filter(Student.student_id == student_id).first()
        or db.query(User).filter(User.user_id == student_id).first()
    ):
        next_number += 1
        student_id = f"{prefix}{next_number:03d}"

    if not student_id:
        raise HTTPException(
            status_code=400,
            detail="Student ID is required"
        )

    existing_student = (
        db.query(Student)
        .filter(Student.student_id == student_id)
        .first()
    )

    if existing_student:
        raise HTTPException(
            status_code=400,
            detail="Student ID already exists"
        )

    if find_user(db, student_id):
        raise HTTPException(
            status_code=400,
            detail="User ID already exists"
        )

    password_hash = hash_password(data.password)
    qr_token = secrets.token_urlsafe(24)
    today = datetime.now().strftime("%Y-%m-%d")

    student = Student(
        student_id=student_id,
        name=data.name,
        roll_no=data.roll_no,
        section=data.section,
        branch=data.branch,
        email=data.email,
        academic_year=data.academic_year,
        committee_role=data.committee_role,
        password_hash=password_hash,
        qr_token=qr_token,
        registered_date=today
    )

    user = User(
        user_id=student_id,
        name=data.name,
        email=data.email,
        password_hash=password_hash,
        role="STUDENT",
        active="YES",
        created_date=today
    )

    try:
        db.add(student)
        db.add(user)
        db.commit()
    except Exception:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail="Could not register student"
        )

    qr_bytes = create_qr_image(qr_token)

    supabase.storage.from_(QR_BUCKET).upload(
        path=f"{student_id}.png",
        file=qr_bytes,
        file_options={
            "content-type": "image/png",
            "upsert": "true"
        }
    )

    return {
        "message": "Student registered successfully",
        "student_id": student_id,
        "qr_token": qr_token,
        "qr_url": f"/qr/{student_id}"
    }


# =========================================================
# GET STUDENTS - HEAD ONLY
# =========================================================

@app.get("/students")
def get_students(
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "HEAD":
        raise HTTPException(
            status_code=403,
            detail="Only Head can view all students"
        )

    students = db.query(Student).all()

    return [
        {
            "student_id": student.student_id,
            "name": student.name,
            "roll_no": student.roll_no,
            "section": student.section,
            "branch": student.branch,
            "email": student.email,
            "academic_year": student.academic_year,
            "committee_role": student.committee_role,
            "registered_date": student.registered_date
        }
        for student in students
    ]








# =========================================================
# DOWNLOAD ALL REGISTERED STUDENTS - HEAD ONLY
# =========================================================

@app.get("/students/export")
def export_students(
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "HEAD":
        raise HTTPException(
            status_code=403,
            detail="Only Head can export student records"
        )

    students = (
        db.query(Student)
        .order_by(Student.student_id.asc())
        .all()
    )

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Registered Students"

    headers = [
        "Sr. No.",
        "IEEE CS Student ID",
        "Name",
        "College Roll Number",
        "Section",
        "Branch",
        "Email",
        "Academic Year",
        "Committee Position",
        "Registration Date"
    ]

    sheet.append(headers)

    for cell in sheet[1]:
        cell.font = cell.font.copy(bold=True)

    for index, student in enumerate(students, start=1):
        sheet.append([
            index,
            student.student_id or "",
            student.name or "",
            student.roll_no or "",
            student.section or "",
            student.branch or "",
            student.email or "",
            student.academic_year or "",
            student.committee_role or "",
            student.registered_date or ""
        ])

    save_session_excel(workbook, io.BytesIO()) if False else None

    for column_cells in sheet.columns:
        max_length = max(
            len(str(cell.value or ""))
            for cell in column_cells
        )
        column_letter = get_column_letter(
            column_cells[0].column
        )
        sheet.column_dimensions[column_letter].width = min(
            max(max_length + 3, 14),
            35
        )

    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    output.seek(0)

    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition":
                'attachment; filename="IEEE_CS_Registered_Students.xlsx"'
        }
    )

# =========================================================
# GET QR
# =========================================================

@app.get("/qr/{student_id}")
def get_qr(
    student_id: str,
    authorization: str | None = Header(None)
):
    current_user = get_current_user(authorization)

    if current_user["role"] == "STUDENT":
        if current_user["user_id"] != student_id:
            raise HTTPException(
                status_code=403,
                detail="You can only view your own QR code"
            )

    try:
        qr_bytes = supabase.storage.from_(QR_BUCKET).download(
            f"{student_id}.png"
        )

        return Response(
            content=qr_bytes,
            media_type="image/png"
        )

    except Exception:
        raise HTTPException(
            status_code=404,
            detail="QR code not found in Supabase Storage"
        )


# =========================================================
# CREATE SESSION - HEAD + SESSION CREATOR
# =========================================================

@app.post("/sessions")
def create_session(
    data: SessionCreate,
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] not in ["HEAD", "SESSION_CREATOR"]:
        raise HTTPException(
            status_code=403,
            detail="You do not have permission to create a session"
        )

    event = data.event.strip()

    if not event:
        raise HTTPException(
            status_code=400,
            detail="Meeting name is required"
        )

    now = datetime.now()

    session_id = (
        "S-"
        + now.strftime("%Y%m%d%H%M%S")
        + "-"
        + secrets.token_hex(3).upper()
    )

    session = MeetingSession(
        session_id=session_id,
        event=event,
        date=now.strftime("%Y-%m-%d"),
        start_time=now.strftime("%H:%M:%S"),
        created_by=current_user["user_id"]
    )

    try:
        db.add(session)
        db.commit()
    except Exception:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail="Could not create session"
        )

    create_session_excel(session_id, event)

    return {
        "message": "Session created successfully",
        "session_id": session_id,
        "event": event
    }


# =========================================================
# GET SESSIONS
# =========================================================

@app.get("/sessions")
def get_sessions(
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] not in ["HEAD", "SESSION_CREATOR"]:
        raise HTTPException(
            status_code=403,
            detail="You do not have permission to view sessions"
        )

    query = db.query(MeetingSession)

    if current_user["role"] == "SESSION_CREATOR":
        query = query.filter(
            MeetingSession.created_by == current_user["user_id"]
        )

    sessions = query.all()

    return [
        {
            "session_id": session.session_id,
            "event": session.event,
            "date": session.date,
            "start_time": session.start_time,
            "created_by": session.created_by
        }
        for session in sessions
    ]


# =========================================================
# MARK ATTENDANCE
# =========================================================

@app.post("/attendance")
def mark_attendance(
    data: AttendanceRequest,
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] not in ["HEAD", "SESSION_CREATOR"]:
        raise HTTPException(
            status_code=403,
            detail="Only authorized attendance staff can scan QR codes"
        )

    session = (
        db.query(MeetingSession)
        .filter(MeetingSession.session_id == data.session_id)
        .first()
    )

    if not session:
        raise HTTPException(
            status_code=404,
            detail="Session not found"
        )

    if (
        current_user["role"] == "SESSION_CREATOR"
        and str(session.created_by) != str(current_user["user_id"])
    ):
        raise HTTPException(
            status_code=403,
            detail="You can only scan attendance for your own session"
        )

    student = (
        db.query(Student)
        .filter(Student.qr_token == data.qr_token)
        .first()
    )

    if not student:
        raise HTTPException(
            status_code=404,
            detail="Invalid student QR code"
        )

    duplicate = (
        db.query(Attendance)
        .filter(
            Attendance.session_id == data.session_id,
            Attendance.student_id == student.student_id
        )
        .first()
    )

    if duplicate:
        raise HTTPException(
            status_code=400,
            detail="Student already marked present"
        )

    now = datetime.now()

    record = Attendance(
        session_id=session.session_id,
        event=session.event,
        student_id=student.student_id,
        name=student.name,
        roll_no=student.roll_no,
        section=student.section,
        branch=student.branch,
        email=student.email,
        date=now.strftime("%Y-%m-%d"),
        time=now.strftime("%H:%M:%S"),
        status="Present"
    )

    try:
        db.add(record)
        db.commit()
    except Exception:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail="Could not mark attendance"
        )

    # Keep the separate per-session Excel report feature.
    # generate_session_excel(db, session)

    return {
    "message": "Attendance marked successfully",
    "student": {
        "student_id": student.student_id,
        "name": student.name,
        "roll_no": student.roll_no,
        "section": student.section,
        "branch": student.branch
    },
    "status": "Present",
    "time": now.strftime("%H:%M:%S")
}





# =========================================================
# ATTENDANCE REPORT
# =========================================================

@app.get("/attendance/{session_id}")
def get_attendance(
    session_id: str,
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] not in ["HEAD", "SESSION_CREATOR"]:
        raise HTTPException(
            status_code=403,
            detail="You do not have permission to view this report"
        )

    session = (
        db.query(MeetingSession)
        .filter(MeetingSession.session_id == session_id)
        .first()
    )

    if not session:
        raise HTTPException(
            status_code=404,
            detail="Session not found"
        )

    if (
        current_user["role"] == "SESSION_CREATOR"
        and str(session.created_by) != str(current_user["user_id"])
    ):
        raise HTTPException(
            status_code=403,
            detail="You can only view your own session"
        )

    total_students = db.query(Student).count()

    records = (
        db.query(Attendance)
        .filter(Attendance.session_id == session_id)
        .all()
    )

    attendance_records = [
        {
            "student_id": record.student_id,
            "name": record.name,
            "roll_no": record.roll_no,
            "section": record.section,
            "branch": record.branch,
            "email": record.email,
            "date": record.date,
            "time": record.time,
            "status": record.status
        }
        for record in records
    ]

    present = len(attendance_records)

    return {
        "session_id": session_id,
        "event": session.event,
        "total_students": total_students,
        "present": present,
        "absent": max(total_students - present, 0),
        "attendance": attendance_records
    }


# =========================================================
# DOWNLOAD PARTICULAR SESSION EXCEL
# =========================================================

@app.get("/download/{session_id}")
def download_session_excel(
    session_id: str,
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] not in ["HEAD", "SESSION_CREATOR"]:
        raise HTTPException(
            status_code=403,
            detail="You do not have permission to download reports"
        )

    session = (
        db.query(MeetingSession)
        .filter(MeetingSession.session_id == session_id)
        .first()
    )

    if not session:
        raise HTTPException(
            status_code=404,
            detail="Session not found"
        )

    if (
        current_user["role"] == "SESSION_CREATOR"
        and str(session.created_by) != str(current_user["user_id"])
    ):
        raise HTTPException(
            status_code=403,
            detail="You can only download your own session"
        )

    path = generate_session_excel(db, session)

    download_name = f"{safe_filename(session.event)}.xlsx"

    return FileResponse(
        path,
        filename=download_name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# =========================================================
# DELETE SESSION - HEAD ONLY
# =========================================================

@app.delete("/sessions/{session_id}")
def delete_session(
    session_id: str,
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "HEAD":
        raise HTTPException(
            status_code=403,
            detail="Only Head can delete a meeting"
        )

    session = (
        db.query(MeetingSession)
        .filter(MeetingSession.session_id == session_id)
        .first()
    )

    if not session:
        raise HTTPException(
            status_code=404,
            detail="Session not found"
        )

    session_file = session_excel_path(
        session.session_id,
        session.event
    )

    try:
        db.query(Attendance).filter(
            Attendance.session_id == session_id
        ).delete(synchronize_session=False)

        db.delete(session)
        db.commit()

    except Exception:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail="Could not delete meeting"
        )

    if session_file.exists():
        try:
            session_file.unlink()
        except OSError:
            pass

    return {
        "success": True,
        "message": "Meeting and attendance data deleted successfully"
    }


# =========================================================
# HEAD CREATES SESSION CREATOR
# =========================================================

@app.post("/session-creators")
def create_session_creator(
    data: SessionCreatorCreate,
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "HEAD":
        raise HTTPException(
            status_code=403,
            detail="Only Head can give session creation access"
        )

    user_id = data.user_id.strip()

    if not user_id:
        raise HTTPException(
            status_code=400,
            detail="User ID is required"
        )

    if find_user(db, user_id):
        raise HTTPException(
            status_code=400,
            detail="User ID already exists"
        )

    user = User(
        user_id=user_id,
        name=data.name,
        email=data.email,
        password_hash=hash_password(data.password),
        role="SESSION_CREATOR",
        active="YES",
        created_date=datetime.now().strftime("%Y-%m-%d")
    )

    try:
        db.add(user)
        db.commit()
    except Exception:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail="Could not create Session Creator account"
        )

    return {
        "message": "Session Creator account created",
        "user_id": user_id,
        "role": "SESSION_CREATOR"
    }


# =========================================================
# VIEW SESSION CREATORS - HEAD ONLY
# =========================================================

@app.get("/session-creators")
def get_session_creators(
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "HEAD":
        raise HTTPException(
            status_code=403,
            detail="Only Head can view session creators"
        )

    users = (
        db.query(User)
        .filter(User.role == "SESSION_CREATOR")
        .all()
    )

    return [
        {
            "user_id": user.user_id,
            "name": user.name,
            "email": user.email,
            "active": user.active
        }
        for user in users
    ]


# =========================================================
# DISABLE SESSION CREATOR
# =========================================================

@app.delete("/session-creators/{user_id}")
def disable_session_creator(
    user_id: str,
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "HEAD":
        raise HTTPException(
            status_code=403,
            detail="Only Head can remove access"
        )

    user = find_user(db, user_id)

    if not user:
        raise HTTPException(
            status_code=404,
            detail="Session Creator not found"
        )

    if user.role != "SESSION_CREATOR":
        raise HTTPException(
            status_code=400,
            detail="This is not a Session Creator account"
        )

    user.active = "NO"

    try:
        db.commit()
    except Exception:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail="Could not remove Session Creator access"
        )

    tokens_to_remove = [
        token
        for token, active_user in ACTIVE_TOKENS.items()
        if str(active_user["user_id"]) == str(user_id)
    ]

    for token in tokens_to_remove:
        ACTIVE_TOKENS.pop(token, None)

    return {
        "message": "Session creation access removed"
    }


# =========================================================
# STUDENT OWN PROFILE
# =========================================================

@app.get("/my-profile")
def my_profile(
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "STUDENT":
        raise HTTPException(
            status_code=403,
            detail="Student access only"
        )

    student = (
        db.query(Student)
        .filter(Student.student_id == current_user["user_id"])
        .first()
    )

    if not student:
        raise HTTPException(
            status_code=404,
            detail="Student profile not found"
        )

    return {
        "student_id": student.student_id,
        "name": student.name,
        "roll_no": student.roll_no,
        "section": student.section,
        "branch": student.branch,
        "email": student.email,
        "academic_year": student.academic_year,
        "committee_role": student.committee_role,
        "registered_date": student.registered_date
    }


# =========================================================
# STUDENT OWN QR CODE
# =========================================================
@app.get("/my-qr")
def my_qr(
    authorization: str | None = Header(None)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "STUDENT":
        raise HTTPException(
            status_code=403,
            detail="Student access only"
        )

    student_id = current_user["user_id"]

    try:
        qr_bytes = supabase.storage.from_(QR_BUCKET).download(
            f"{student_id}.png"
        )

        return Response(
            content=qr_bytes,
            media_type="image/png"
        )

    except Exception:
        raise HTTPException(
            status_code=404,
            detail="QR code not found in Supabase Storage"
        )

# =========================================================
# STUDENT OWN ATTENDANCE
# =========================================================

@app.get("/my-attendance")
def my_attendance(
    authorization: str | None = Header(None),
    db: DbSession = Depends(get_db)
):
    current_user = get_current_user(authorization)

    if current_user["role"] != "STUDENT":
        raise HTTPException(
            status_code=403,
            detail="Student access only"
        )

    records = (
        db.query(Attendance)
        .filter(Attendance.student_id == current_user["user_id"])
        .all()
    )

    return [
        {
            "session_id": record.session_id,
            "event": record.event,
            "name": record.name,
            "roll_no": record.roll_no,
            "section": record.section,
            "branch": record.branch,
            "email": record.email,
            "date": record.date,
            "time": record.time,
            "status": record.status
        }
        for record in records
    ]


# =========================================================
# HEALTH
# =========================================================

@app.get("/health")
def health():
    return {
        "status": "running"
    }


# =========================================================
# HOME
# =========================================================

@app.get("/")
def home():
    return {
        "message": "IEEE CIS Attendance System API is running"
    }
