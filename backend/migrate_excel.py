import uuid
from pathlib import Path
from openpyxl import load_workbook

from database import SessionLocal
from models import User, Student, Session, Attendance


EXCEL_FILE = Path(__file__).with_name("attendance.xlsx")


def clean(value):
    if value is None:
        return None
    return str(value).strip()


def migrate():
    if not EXCEL_FILE.exists():
        raise FileNotFoundError("attendance.xlsx not found")

    workbook = load_workbook(EXCEL_FILE, data_only=True)
    db = SessionLocal()

    try:
        sheets = {
            "Users": User,
            "Students": Student,
            "Sessions": Session,
            "Attendance": Attendance,
        }

        for sheet_name, model in sheets.items():
            worksheet = workbook[sheet_name]
            headers = [
                clean(cell.value)
                for cell in worksheet[1]
            ]

            for row in worksheet.iter_rows(min_row=2, values_only=True):
                values = dict(zip(headers, row))

                if not any(value is not None for value in row):
                    continue

                if model == Attendance:
                    record = Attendance(
                        id=str(uuid.uuid4()),
                        session_id=clean(values.get("Session ID")),
                        event=clean(values.get("Event")),
                        student_id=clean(values.get("Student ID")),
                        name=clean(values.get("Name")),
                        roll_no=clean(values.get("Roll No.")),
                        section=clean(values.get("Section")),
                        branch=clean(values.get("Branch")),
                        email=clean(values.get("Email")),
                        date=clean(values.get("Date")),
                        time=clean(values.get("Time")),
                        status=clean(values.get("Status")),
                    )
                else:
                    mapping = {
                        "User ID": "user_id",
                        "Student ID": "student_id",
                        "Session ID": "session_id",
                        "Name": "name",
                        "Email": "email",
                        "Password Hash": "password_hash",
                        "Role": "role",
                        "Active": "active",
                        "Created Date": "created_date",
                        "Roll No.": "roll_no",
                        "Section": "section",
                        "Branch": "branch",
                        "QR Token": "qr_token",
                        "Registered Date": "registered_date",
                        "Event": "event",
                        "Date": "date",
                        "Start Time": "start_time",
                        "Created By": "created_by",
                    }

                    data = {
                        mapping[key]: clean(value)
                        for key, value in values.items()
                        if key in mapping
                    }
                    record = model(**data)

                db.add(record)

            db.flush()
            print(f"{sheet_name}: imported")

        db.commit()
        print("Migration completed successfully.")

    except Exception:
        db.rollback()
        raise
    finally:
        db.close()
        workbook.close()


if __name__ == "__main__":
    migrate()