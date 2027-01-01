
import csv
import io
import secrets
import hashlib
from pathlib import Path
from datetime import datetime

import qrcode
from dotenv import load_dotenv
from supabase import create_client

from database import SessionLocal
from models import User, Student


BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

supabase = create_client(
    __import__("os").getenv("SUPABASE_URL"),
    __import__("os").getenv("SUPABASE_SERVICE_ROLE_KEY")
)

BUCKET = "student-qr-codes"


def make_qr(token):
    image = qrcode.make(token)
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()


def main():
    csv_path = input("Enter your Google Forms CSV path: ").strip().strip('"')

    if not Path(csv_path).is_file():
        print("CSV file not found.")
        return

    db = SessionLocal()

    year = datetime.now().year
    prefix = f"CIS{year}"

    student_ids = db.query(Student.student_id).filter(
        Student.student_id.like(f"{prefix}%")
    ).all()

    user_ids = db.query(User.user_id).filter(
        User.user_id.like(f"{prefix}%")
    ).all()

    existing_ids = student_ids + user_ids

    numbers = [
        int(row[0][len(prefix):])
        for row in existing_ids
        if row[0][len(prefix):].isdigit()
    ]

    next_number = max(numbers, default=0) + 1

    credentials_path = BASE_DIR / "student_login_details.csv"

    imported = 0
    skipped = 0

    try:
        with open(csv_path, encoding="utf-8-sig", newline="") as file:
            reader = csv.DictReader(file)

            required = [
                "Name", "Roll no.", "Email Address",
                "Section", "Branch", "Academic Year", "ROLE"
            ]

            if not reader.fieldnames or any(
                field not in reader.fieldnames for field in required
            ):
                print("CSV headers do not match. Please check your column names.")
                return

            with open(credentials_path, "w", newline="", encoding="utf-8") as output:
                writer = csv.writer(output)
                writer.writerow([
                    "Student ID", "Name", "Email", "Temporary Password"
                ])

                for row in reader:
                    name = (row.get("Name") or "").strip()
                    roll = (row.get("Roll no.") or "").strip()
                    email = (row.get("Email Address") or "").strip()
                    section = (row.get("Section") or "").strip()
                    branch = (row.get("Branch") or "").strip()
                    academic_year = (row.get("Academic Year") or "").strip()
                    committee_position = (row.get("ROLE") or "").strip()

                    if not name or not roll or not email:
                        print("Skipped row with missing name, roll number or email.")
                        skipped += 1
                        continue

                    existing = db.query(Student).filter(
                        Student.email == email
                    ).first()

                    if existing or db.query(User).filter(
                        User.email == email
                    ).first():
                        print(f"Already registered: {name}")
                        skipped += 1
                        continue

                    student_id = f"{prefix}{next_number:03d}"
                    next_number += 1

                    password = secrets.token_urlsafe(9)
                    password_hash = hashlib.sha256(
                        password.encode()
                    ).hexdigest()

                    qr_token = secrets.token_urlsafe(24)
                    today = datetime.now().strftime("%Y-%m-%d")

                    student = Student(
                        student_id=student_id,
                        name=name,
                        roll_no=roll,
                        section=section,
                        branch=branch,
                        email=email,
                        academic_year=academic_year,
                        committee_role=committee_position,
                        password_hash=password_hash,
                        qr_token=qr_token,
                        registered_date=today
                    )

                    user = User(
                        user_id=student_id,
                        name=name,
                        email=email,
                        password_hash=password_hash,
                        role="STUDENT",
                        active="YES",
                        created_date=today
                    )

                    try:
                        db.add(student)
                        db.add(user)
                        db.commit()

                        writer.writerow([
                            student_id, name, email, password
                        ])
                        output.flush()

                        supabase.storage.from_(BUCKET).upload(
                            path=f"{student_id}.png",
                            file=make_qr(qr_token),
                            file_options={
                                "content-type": "image/png",
                                "upsert": "true"
                            }
                        )

                        imported += 1
                        print(f"Imported: {student_id} - {name}")

                    except Exception as error:
                        db.rollback()
                        print(f"Import/QR error for {name}: {error}")
                        skipped += 1

    finally:
        db.close()

    print("\nIMPORT FINISHED")
    print("Imported:", imported)
    print("Skipped:", skipped)
    print("Login details saved at:", credentials_path)


if __name__ == "__main__":
    main()
