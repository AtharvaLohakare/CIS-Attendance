import uuid
from sqlalchemy import Column, String, Integer
from database import Base


import smtplib
import hmac
import uuid

from email.message import EmailMessage
from models import PasswordResetOTP
from models import (
    User,
    Student,
    Session as MeetingSession,
    Attendance,
    PasswordResetOTP
)

class User(Base):
    __tablename__ = "users"

    user_id = Column(String, primary_key=True)
    name = Column(String)
    email = Column(String)
    password_hash = Column(String)
    role = Column(String)
    active = Column(String)
    created_date = Column(String)


class Student(Base):
    __tablename__ = "students"

    student_id = Column(String, primary_key=True)
    name = Column(String)
    roll_no = Column(String)
    section = Column(String)
    branch = Column(String)
    email = Column(String)
    academic_year = Column(String)
    committee_role = Column(String)
    password_hash = Column(String)
    qr_token = Column(String)
    registered_date = Column(String)


class Session(Base):
    __tablename__ = "sessions"

    session_id = Column(String, primary_key=True)
    event = Column(String)
    date = Column(String)
    start_time = Column(String)
    created_by = Column(String)


class Attendance(Base):
    __tablename__ = "attendance"

    id = Column(String, primary_key=True, default=lambda: str(uuid.uuid4()))
    session_id = Column(String)
    event = Column(String)
    student_id = Column(String)
    name = Column(String)
    roll_no = Column(String)
    section = Column(String)
    branch = Column(String)
    email = Column(String)
    date = Column(String)
    time = Column(String)
    status = Column(String)





class PasswordResetOTP(Base):
    __tablename__ = "password_reset_otps"

    request_id = Column(String, primary_key=True)
    student_id = Column(String, nullable=False)
    otp_hash = Column(String, nullable=False)
    expires_at = Column(String, nullable=False)
    attempts = Column(Integer, default=0)
    used = Column(String, default="NO")
    created_at = Column(String, nullable=False)