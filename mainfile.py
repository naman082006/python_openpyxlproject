
import openpyxl as op
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import date, datetime
from pathlib import Path
import os

FILENAME = "Student.xlsx"

STUDENT_HEADERS = [
    "ROLLNO", "STUDENT_NAME", "CLASS",
    "CITY", "EMAIL", "PHONE", "ADDED_ON"
]

ATTENDANCE_HEADERS = [
    "DATE", "ROLLNO", "STUDENT_NAME", "STATUS"
]

MARKS_HEADERS = [
    "ROLLNO", "STUDENT_NAME", "SUBJECT",
    "MAX_MARKS", "MARKS_OBTAINED", "EXAM_DATE"
]

WB_Main = None



def clear_screen():
    os.system("cls" if os.name == "nt" else "clear")


def pause():
    while True:
        choice = input("\nPress 1 to continue: ").strip()
        if choice == "1":
            break
        print("Please press 1 to continue.")


def heading(title):
    print("\n" + "=" * 65)
    print(title.center(65))
    print("=" * 65)


def clean_input(prompt):
    return input(prompt).strip()


def setup_database():
    global WB_Main

    if Path(FILENAME).exists():
        try:
            WB_Main = op.load_workbook(FILENAME)
        except PermissionError:
            print(f"Please close {FILENAME} in Microsoft Excel.")
            raise SystemExit
        except Exception as error:
            print("Unable to open workbook:", error)
            raise SystemExit
    else:
        WB_Main = op.Workbook()
        WB_Main.active.title = "Student_info"

    required_sheets = {
        "Student_info": STUDENT_HEADERS,
        "Attendance": ATTENDANCE_HEADERS,
        "Marks": MARKS_HEADERS
    }

    for sheet_name, headers in required_sheets.items():
        if sheet_name not in WB_Main.sheetnames:
            ws = WB_Main.create_sheet(sheet_name)
            ws.append(headers)
        else:
            ws = WB_Main[sheet_name]

            if ws.max_row == 1 and all(
                cell.value is None for cell in ws[1]
            ):
                ws.append(headers)

    student_ws = WB_Main["Student_info"]

    if student_ws.max_column < 7:
        student_ws.cell(1, 7).value = "ADDED_ON"

    save_database()


def style_workbook():
    for ws in WB_Main.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="176B55")
            cell.alignment = Alignment(horizontal="center")

        for column_cells in ws.columns:
            letter = column_cells[0].column_letter
            max_length = max(
                len(str(cell.value)) if cell.value is not None else 0
                for cell in column_cells
            )
            ws.column_dimensions[letter].width = min(
                max(max_length + 3, 13), 28
            )


def save_database():
    try:
        style_workbook()
        WB_Main.save(FILENAME)
        return True
    except PermissionError:
        print(
            f"\nPlease close '{FILENAME}' in Excel "
            "and try again."
        )
        return False
    except Exception as error:
        print("Unable to save workbook:", error)
        return False


def get_student_row(roll_no):
    ws = WB_Main["Student_info"]
    roll_no = roll_no.strip().upper()

    for row in range(2, ws.max_row + 1):
        value = str(ws.cell(row, 1).value or "").strip().upper()

        if value == roll_no:
            return row

    return None


def student_name(roll_no):
    row = get_student_row(roll_no)

    if row is None:
        return None

    return WB_Main["Student_info"].cell(row, 2).value


def next_roll_number():
    ws = WB_Main["Student_info"]
    highest = 1000

    for row in range(2, ws.max_row + 1):
        value = str(ws.cell(row, 1).value or "").upper()

        if value.startswith("STUD") and value[4:].isdigit():
            highest = max(highest, int(value[4:]))

    return f"STUD{highest + 1}"


def valid_email(email):
    return (
        "@" in email
        and "." in email.rsplit("@", 1)[-1]
        and " " not in email
    )


def valid_phone(phone):
    return phone.isdigit() and len(phone) == 10


def get_student_input(existing=None):
    labels = [
        "Student Name", "Class", "City",
        "Email", "Phone Number"
    ]

    values = []
    old_values = existing or ["", "", "", "", ""]

    for index, label in enumerate(labels):
        while True:
            if existing:
                value = clean_input(
                    f"Enter {label} [{old_values[index]}]: "
                )
                if value == "":
                    value = str(old_values[index] or "")
            else:
                value = clean_input(f"Enter {label}: ")

            if not value:
                print(label, "cannot be empty.")
            elif index == 3 and not valid_email(value):
                print("Enter a valid email address.")
            elif index == 4 and not valid_phone(value):
                print("Phone number must contain 10 digits.")
            else:
                values.append(value)
                break

    return values


def all_student_rows():
    ws = WB_Main["Student_info"]

    return [
        list(row)
        for row in ws.iter_rows(min_row=2, values_only=True)
        if row[0]
    ]


def print_student_table(rows):
    if not rows:
        print("\nNo student records found.")
        return

    print(
        f"\n{'ROLL NO':<13}{'STUDENT NAME':<22}"
        f"{'CLASS':<14}{'CITY':<16}{'EMAIL':<27}{'PHONE':<13}"
    )
    print("-" * 105)

    for row in rows:
        values = [str(value or "") for value in row[:6]]

        print(
            f"{values[0]:<13}{values[1]:<22}"
            f"{values[2]:<14}{values[3]:<16}"
            f"{values[4]:<27}{values[5]:<13}"
        )

    print("-" * 105)
    print("Total records:", len(rows))


def dashboard_module():
    heading("STUDENT MANAGEMENT SYSTEM - DASHBOARD")

    students = all_student_rows()
    attendance = WB_Main["Attendance"]
    marks = WB_Main["Marks"]

    print("Total Students      :", len(students))
    print("Attendance Entries  :", max(attendance.max_row - 1, 0))
    print("Marks Entries       :", max(marks.max_row - 1, 0))

def add_student_module():
    heading("ADD NEW STUDENT")

    data = get_student_input()
    roll_no = next_roll_number()

    ws = WB_Main["Student_info"]
    ws.append([roll_no] + data + [date.today().isoformat()])

    if save_database():
        print("\nStudent added successfully!")
        print("Roll Number:", roll_no)


def view_students_module():
    heading("ALL STUDENT RECORDS")
    print_student_table(all_student_rows())


def search_student_module():
    heading("SEARCH STUDENT")

    query = clean_input(
        "Enter roll number, name, class or city: "
    ).lower()

    if not query:
        print("Search value cannot be empty.")
        return

    matches = []

    for row in all_student_rows():
        if any(
            query in str(value or "").lower()
            for value in row[:6]
        ):
            matches.append(row)

    print_student_table(matches)


def update_student_module():
    heading("UPDATE STUDENT")

    roll_no = clean_input("Enter student roll number: ").upper()
    row_num = get_student_row(roll_no)

    if row_num is None:
        print("Student not found.")
        return

    ws = WB_Main["Student_info"]

    old_values = [
        ws.cell(row_num, col).value
        for col in range(2, 7)
    ]

    print("\nLeave a field blank to keep its current value.")

    updated = get_student_input(existing=old_values)

    for col, value in enumerate(updated, start=2):
        ws.cell(row_num, col).value = value

    for sheet_name in ("Attendance", "Marks"):
        linked_ws = WB_Main[sheet_name]

        for row in range(2, linked_ws.max_row + 1):
            if (
                str(linked_ws.cell(row, 2 if sheet_name == "Attendance" else 1).value or "")
                .strip().upper() == roll_no
            ):
                name_col = 3 if sheet_name == "Attendance" else 2
                linked_ws.cell(row, name_col).value = updated[0]

    if save_database():
        print("Student details updated successfully.")


def delete_student_module():
    heading("DELETE STUDENT")

    roll_no = clean_input("Enter student roll number: ").upper()
    row_num = get_student_row(roll_no)

    if row_num is None:
        print("Student not found.")
        return

    print("Student:", student_name(roll_no))

    confirm = clean_input(
        "Type DELETE to remove this student and linked records: "
    )

    if confirm != "DELETE":
        print("Delete cancelled.")
        return

    WB_Main["Student_info"].delete_rows(row_num, 1)

    for sheet_name in ("Attendance", "Marks"):
        ws = WB_Main[sheet_name]
        roll_col = 2 if sheet_name == "Attendance" else 1

        for row in range(ws.max_row, 1, -1):
            value = str(ws.cell(row, roll_col).value or "").upper()

            if value == roll_no:
                ws.delete_rows(row, 1)

    if save_database():
        print("Student and linked records deleted successfully.")


def student_profile_module():
    heading("STUDENT PROFILE")

    roll_no = clean_input("Enter student roll number: ").upper()
    row_num = get_student_row(roll_no)

    if row_num is None:
        print("Student not found.")
        return

    ws = WB_Main["Student_info"]

    print("\nSTUDENT DETAILS")

    for col, label in enumerate(STUDENT_HEADERS, start=1):
        print(f"{label:<18}: {ws.cell(row_num, col).value}")

    attendance_summary(roll_no, False)
    marks_report_for_student(roll_no, False)


def mark_attendance_module():
    heading("MARK STUDENT ATTENDANCE")

    roll_no = clean_input("Enter student roll number: ").upper()
    name = student_name(roll_no)

    if name is None:
        print("Student not found. Add the student first.")
        return

    today = date.today().isoformat()
    ws = WB_Main["Attendance"]

    for row in range(2, ws.max_row + 1):
        if (
            str(ws.cell(row, 1).value) == today
            and str(ws.cell(row, 2).value).upper() == roll_no
        ):
            print("Attendance already marked today.")
            return

    while True:
        status = clean_input(
            "Enter status (P = Present / A = Absent): "
        ).upper()

        if status in ("P", "A"):
            break

        print("Please enter P or A.")

    attendance_status = "Present" if status == "P" else "Absent"

    ws.append([today, roll_no, name, attendance_status])

    if save_database():
        print(f"Attendance marked: {name} - {attendance_status}")


def view_attendance_module():
    heading("ATTENDANCE RECORDS")

    ws = WB_Main["Attendance"]

    query = clean_input(
        "Enter date (YYYY-MM-DD) or press ENTER for all: "
    )

    found = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and (not query or str(row[0]) == query):
            found.append(row)

    if not found:
        print("No attendance records found.")
        return

    print(
        f"\n{'DATE':<14}{'ROLL NO':<14}"
        f"{'STUDENT NAME':<25}{'STATUS':<12}"
    )
    print("-" * 65)

    for row in found:
        print(
            f"{str(row[0]):<14}{str(row[1]):<14}"
            f"{str(row[2]):<25}{str(row[3]):<12}"
        )

    print("\nTotal entries:", len(found))


def attendance_summary(roll_no, show_heading=True):
    if show_heading:
        heading("ATTENDANCE SUMMARY")

    ws = WB_Main["Attendance"]
    present = 0
    absent = 0

    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 2).value or "").upper() == roll_no.upper():
            status = str(ws.cell(row, 4).value or "").lower()

            if status == "present":
                present += 1
            else:
                absent += 1

    total = present + absent
    percentage = present / total * 100 if total else 0

    print(f"\nStudent: {student_name(roll_no)} ({roll_no})")
    print(f"Present: {present} | Absent: {absent} | Total: {total}")
    print(f"Attendance Percentage: {percentage:.2f}%")

    if total:
        print(
            "Attendance Status:",
            "GOOD" if percentage >= 75 else "LOW - Below 75%"
        )


def attendance_summary_module():
    heading("ATTENDANCE SUMMARY")

    roll_no = clean_input("Enter student roll number: ").upper()

    if get_student_row(roll_no) is None:
        print("Student not found.")
        return

    attendance_summary(roll_no, False)


def add_marks_module():
    heading("ADD EXAM MARKS")

    roll_no = clean_input("Enter student roll number: ").upper()
    name = student_name(roll_no)

    if name is None:
        print("Student not found.")
        return

    subject = clean_input("Enter subject name: ").title()

    if not subject:
        print("Subject cannot be empty.")
        return

    while True:
        try:
            maximum = float(clean_input("Enter maximum marks: "))
            obtained = float(clean_input("Enter marks obtained: "))

            if maximum <= 0 or obtained < 0 or obtained > maximum:
                print("Marks must be between 0 and maximum marks.")
                continue

            break

        except ValueError:
            print("Enter numbers only.")

    exam_date = clean_input(
        "Enter exam date (YYYY-MM-DD) or press ENTER for today: "
    )

    if not exam_date:
        exam_date = date.today().isoformat()
    else:
        try:
            datetime.strptime(exam_date, "%Y-%m-%d")
        except ValueError:
            print("Invalid date format.")
            return

    ws = WB_Main["Marks"]

    for row in range(2, ws.max_row + 1):
        if (
            str(ws.cell(row, 1).value).upper() == roll_no
            and str(ws.cell(row, 3).value).lower() == subject.lower()
            and str(ws.cell(row, 6).value) == exam_date
        ):
            print("Marks for this subject and date already exist.")
            return

    ws.append([
        roll_no, name, subject,
        maximum, obtained, exam_date
    ])

    if save_database():
        print("Marks saved successfully.")


def grade_from_percentage(percentage):
    if percentage >= 90:
        return "A+"
    elif percentage >= 80:
        return "A"
    elif percentage >= 70:
        return "B"
    elif percentage >= 60:
        return "C"
    elif percentage >= 50:
        return "D"
    else:
        return "F"


def marks_report_for_student(roll_no, show_heading=True):
    if show_heading:
        heading("STUDENT MARKS REPORT")

    ws = WB_Main["Marks"]

    total_max = 0
    total_obtained = 0
    records = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if str(row[0] or "").upper() == roll_no.upper():
            records.append(row)
            total_max += float(row[3] or 0)
            total_obtained += float(row[4] or 0)

    if not records:
        print("No marks records found.")
        return

    print(
        f"\n{'SUBJECT':<22}{'MAX MARKS':<15}"
        f"{'OBTAINED':<15}{'EXAM DATE':<15}"
    )
    print("-" * 67)

    for row in records:
        print(
            f"{str(row[2]):<22}{str(row[3]):<15}"
            f"{str(row[4]):<15}{str(row[5]):<15}"
        )

    percentage = (
        total_obtained / total_max * 100
        if total_max else 0
    )

    print("-" * 67)
    print(f"Total: {total_obtained:g}/{total_max:g}")
    print(f"Percentage: {percentage:.2f}%")
    print(f"Grade: {grade_from_percentage(percentage)}")
    print(
        "Result:",
        "PASS" if percentage >= 40 else "NEEDS IMPROVEMENT"
    )


def marks_report_module():
    heading("STUDENT MARKS REPORT")

    roll_no = clean_input("Enter student roll number: ").upper()

    if get_student_row(roll_no) is None:
        print("Student not found.")
        return

    marks_report_for_student(roll_no, False)


def student_menu():
    while True:
        clear_screen()
        heading("STUDENT MANAGEMENT")

        print("1. Add New Student")
        print("2. View All Students")
        print("3. Search Student")
        print("4. Update Student")
        print("5. Delete Student")
        print("6. View Student Profile")
        print("0. Back to Main Menu")

        choice = clean_input("\nEnter your choice: ")

        if choice == "1":
            add_student_module()
        elif choice == "2":
            view_students_module()
        elif choice == "3":
            search_student_module()
        elif choice == "4":
            update_student_module()
        elif choice == "5":
            delete_student_module()
        elif choice == "6":
            student_profile_module()
        elif choice == "0":
            break
        else:
            print("Invalid choice.")

        if choice != "0":
            pause()


def attendance_menu():
    while True:
        clear_screen()
        heading("ATTENDANCE MANAGEMENT")

        print("1. Mark Attendance")
        print("2. View Attendance Records")
        print("3. Student Attendance Summary")
        print("0. Back to Main Menu")

        choice = clean_input("\nEnter your choice: ")

        if choice == "1":
            mark_attendance_module()
        elif choice == "2":
            view_attendance_module()
        elif choice == "3":
            attendance_summary_module()
        elif choice == "0":
            break
        else:
            print("Invalid choice.")

        if choice != "0":
            pause()


def marks_menu():
    while True:
        clear_screen()
        heading("MARKS MANAGEMENT")

        print("1. Add Exam Marks")
        print("2. View Student Marks Report")
        print("0. Back to Main Menu")

        choice = clean_input("\nEnter your choice: ")

        if choice == "1":
            add_marks_module()
        elif choice == "2":
            marks_report_module()
        elif choice == "0":
            break
        else:
            print("Invalid choice.")

        if choice != "0":
            pause()


def main_menu():
    while True:
        clear_screen()
        heading("STUDENT MANAGEMENT SYSTEM")

        print("1. Dashboard")
        print("2. Student Management")
        print("3. Attendance Management")
        print("4. Marks Management")
        print("0. Exit")

        choice = clean_input("\nEnter your choice: ")

        if choice == "1":
            dashboard_module()
            pause()

        elif choice == "2":
            student_menu()

        elif choice == "3":
            attendance_menu()

        elif choice == "4":
            marks_menu()

        elif choice == "0":
            print("\nThank you for using Student Management System!")
            break

        else:
            print("\nInvalid choice.")
            pause()


if __name__ == "__main__":
    setup_database()
    main_menu()
