# Attendance Tracker

A simple Python project that records student leaves in an Excel sheet and sends email alerts when attendance gets low.

## Features
- Subject-wise leave tracking (CI, Python, DM)
- Mark several absent students at once
- Warning email when a student reaches 2 leaves
- Alert to both student and staff above 2 leaves
- Creates a sample Excel file automatically on first run
- Demo mode that works without any email password
- Email and password are kept out of the code

## Tech Used
- Python 3
- openpyxl (Excel handling)
- smtplib (sending email)

## How to Run
1. Install the library:
   ```
   pip install openpyxl
   ```
2. Run the program:
   ```
   python attendance.py
   ```
3. Enter the subject code (1, 2 or 3), then the absent roll numbers separated by spaces.
4. Enter 0 to exit.

## Excel Format
| rollno | mailid | CI | Python | DM |
|---|---|---|---|---|
| 1 | student1@example.com | 0 | 0 | 0 |

## Sending Real Emails (Optional)
Create a `.env` file in the same folder:
```
SENDER_EMAIL=your_email@gmail.com
APP_PASSWORD=your_app_password
STAFF_1=staff_email@gmail.com
```
`STAFF_2` and `STAFF_3` set the staff email for Python and DM.
Use a Gmail App Password and never upload the `.env` file.

## Future Improvements
- Attendance percentage report
- Simple graphical interface
- Add new students from the program

