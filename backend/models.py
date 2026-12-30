import uuid
from sqlalchemy import Column, String
from database import Base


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