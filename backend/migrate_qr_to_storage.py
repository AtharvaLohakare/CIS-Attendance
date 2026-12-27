import io
from pathlib import Path

import qrcode
from dotenv import load_dotenv
from supabase import create_client

from database import SessionLocal
from models import Student

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

SUPABASE_URL = __import__("os").getenv("SUPABASE_URL")
SUPABASE_SERVICE_ROLE_KEY = __import__("os").getenv("SUPABASE_SERVICE_ROLE_KEY")

supabase = create_client(SUPABASE_URL, SUPABASE_SERVICE_ROLE_KEY)

QR_BUCKET = "student-qr-codes"


def create_qr_image(qr_token):
    image = qrcode.make(qr_token)
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()


db = SessionLocal()

try:
    students = db.query(Student).all()

    print(f"Found {len(students)} students.")

    for student in students:
        if not student.qr_token:
            print(f"Skipped student {student.student_id}: QR token missing.")
            continue

        qr_bytes = create_qr_image(student.qr_token)

        supabase.storage.from_(QR_BUCKET).upload(
            path=f"{student.student_id}.png",
            file=qr_bytes,
            file_options={
                "content-type": "image/png",
                "upsert": "true"
            }
        )

        print(f"Uploaded QR for student {student.student_id}")

    print("QR migration completed!")

except Exception as e:
    print("Migration failed:", str(e))

finally:
    db.close()