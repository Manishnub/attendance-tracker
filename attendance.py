"""Attendance tracker: leaves ginta hai aur limit par email bhejta hai."""
import os
import smtplib
from email.message import EmailMessage

import openpyxl

FILE = "attendance.xlsx"
LIMIT = 2  # itni leaves par warning, isse zyada par student + staff ko mail
SUBJECTS = {1: "CI", 2: "Python", 3: "DM"}


def load_env(path=".env"):
    """.env file se settings padhta hai (password code mein nahi rehta)."""
    if not os.path.exists(path):
        return
    with open(path, encoding="utf-8") as f:
        for line in f:
            if "=" in line and not line.startswith("#"):
                key, value = line.strip().split("=", 1)
                os.environ.setdefault(key, value)


def send_mail(to, subject, body):
    sender = os.getenv("SENDER_EMAIL")
    password = os.getenv("APP_PASSWORD")
    if not sender or not password:
        print(f"[DEMO, mail nahi gaya] To: {to} | {body}")
        return
    msg = EmailMessage()
    msg["From"], msg["To"], msg["Subject"] = sender, to, subject
    msg.set_content(body)
    try:
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=60) as server:
            server.starttls()
            server.login(sender, password)
            server.send_message(msg)
        print("Mail sent:", to)
    except (smtplib.SMTPException, OSError) as error:
        print("Mail fail:", to, error)


def create_sheet():
    """Pehli baar chalane par sample Excel banata hai."""
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["rollno", "mailid", *SUBJECTS.values()])
    for roll in (1, 2, 3):
        sheet.append([roll, f"student{roll}@example.com", 0, 0, 0])
    book.save(FILE)


def mark_absent(sheet, roll, code):
    for row in range(2, sheet.max_row + 1):
        if sheet.cell(row, 1).value != roll:
            continue
        cell = sheet.cell(row, code + 2)
        cell.value += 1
        email = sheet.cell(row, 2).value
        name = SUBJECTS[code]
        if cell.value == LIMIT:
            send_mail(email, "Attendance warning",
                      f"Warning: {name} mein {LIMIT} leaves ho gayi hain.")
        elif cell.value > LIMIT:
            send_mail(email, "Low attendance",
                      f"{name} mein aapki attendance kam hai.")
            staff = os.getenv(f"STAFF_{code}", f"staff{code}@example.com")
            send_mail(staff, "Low attendance report",
                      f"Roll no {roll} ki {name} mein attendance kam hai.")
        return
    print("Roll number nahi mila:", roll)


def main():
    load_env()
    if not os.path.exists(FILE):
        create_sheet()
    book = openpyxl.load_workbook(FILE)
    sheet = book.active

    while True:
        try:
            code = int(input("Subject (1=CI, 2=Python, 3=DM, 0=exit): "))
            if code == 0:
                break
            if code not in SUBJECTS:
                print("Galat subject code")
                continue
            rolls = {int(x) for x in input("Absent roll numbers: ").split()}
        except ValueError:
            print("Sirf numbers daalo")
            continue
        for roll in sorted(rolls):
            mark_absent(sheet, roll, code)
        book.save(FILE)
        print("Saved!")


if __name__ == "__main__":
    main()