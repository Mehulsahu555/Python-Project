import os
from datetime import datetime
from openpyxl import Workbook, load_workbook

FILE = "Employee.xlsx"
SHEETS = {
    "Employees": ["ID", "Name", "Department", "Designation", "City", "Phone"],
    "Attendance": ["Date", "ID", "Status"],
    "Salary": ["Month", "ID", "Basic", "Allowances", "Deductions", "Net Salary"],
}


def open_book():
    if os.path.exists(FILE):
        return load_workbook(FILE)
    wb = Workbook()
    wb.remove(wb.active)
    for name, headers in SHEETS.items():
        wb.create_sheet(name).append(headers)
    wb.save(FILE)
    return wb


wb = open_book()
employees, attendance, salary = (wb[n] for n in SHEETS)


def save():
    try:
        wb.save(FILE)
        print("Saved.")
    except PermissionError:
        print("Close Employee.xlsx in Excel, then save any record again.")


def rows(ws):
    return [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0] is not None]


def ask(label):
    while True:
        value = input(label + ": ").strip()
        if value.startswith("="):
            print("Text cannot start with =")
        elif value:
            return value
        else:
            print("This field is required.")


def ask_amount(label):
    while True:
        try:
            value = float(ask(label))
            if 0 <= value < float("inf"):
                return value
        except ValueError:
            pass
        print("Enter a number, 0 or more.")


def ask_date(label, fmt, hint):
    while True:
        value = input(f"{label} ({hint}, Enter = current): ").strip()
        if not value:
            return datetime.now().strftime(fmt)
        try:
            return datetime.strptime(value, fmt).strftime(fmt)
        except ValueError:
            print("Wrong format.")


def show(headers, data):
    if not data:
        print("No records found.")
        return
    print(" | ".join(headers))
    print("-" * 60)
    for r in data:
        print(" | ".join(str(v) for v in r))


def find_row(emp_id):
    for i in range(2, employees.max_row + 1):
        if str(employees.cell(i, 1).value).lower() == emp_id.lower():
            return i
    return None


def get_employee():
    row = find_row(ask("Employee ID"))
    if row is None:
        print("Employee not found.")
    return row


def dashboard():
    print("Total employees   :", len(rows(employees)))
    print("Attendance entries:", len(rows(attendance)))
    print("Salary entries    :", len(rows(salary)))


def add_employee():
    emp_id = ask("Employee ID")
    # Old IDs stay reserved so a new person never inherits old records
    used = {str(r[1]).lower() for ws in (attendance, salary) for r in rows(ws)}
    if find_row(emp_id) or emp_id.lower() in used:
        print("This ID is already used.")
        return
    employees.append([emp_id] + [ask(h) for h in SHEETS["Employees"][1:]])
    save()


def view_employees():
    show(SHEETS["Employees"], rows(employees))


def search_employees():
    key = ask("Search by ID, name, department or city").lower()
    found = [r for r in rows(employees)
             if any(key in str(r[i]).lower() for i in (0, 1, 2, 4))]
    show(SHEETS["Employees"], found)


def update_employee():
    row = get_employee()
    if row:
        for col, header in enumerate(SHEETS["Employees"][1:], start=2):
            value = input(f"{header} [{employees.cell(row, col).value}]: ").strip()
            if value and not value.startswith("="):
                employees.cell(row, col).value = value
        save()


def delete_employee():
    row = get_employee()
    if row and ask("Delete this employee? (y/n)").lower() == "y":
        employees.delete_rows(row)
        save()


def profile():
    row = get_employee()
    if row:
        for col, header in enumerate(SHEETS["Employees"], start=1):
            print(f"{header:12}: {employees.cell(row, col).value}")


def mark_attendance():
    row = get_employee()
    if not row:
        return
    emp_id = employees.cell(row, 1).value
    date = ask_date("Date", "%Y-%m-%d", "YYYY-MM-DD")
    status = ""
    while status not in ("P", "A"):
        status = ask("Present or Absent (P/A)").upper()
    status = "Present" if status == "P" else "Absent"
    for r in attendance.iter_rows(min_row=2):
        if r[0].value == date and r[1].value == emp_id:
            r[2].value = status  # replace instead of adding twice
            break
    else:
        attendance.append([date, emp_id, status])
    save()


def attendance_by_date():
    date = ask_date("Date", "%Y-%m-%d", "YYYY-MM-DD")
    show(SHEETS["Attendance"], [r for r in rows(attendance) if r[0] == date])


def attendance_summary():
    row = get_employee()
    if not row:
        return
    emp_id = employees.cell(row, 1).value
    records = [r for r in rows(attendance) if r[1] == emp_id]
    if not records:
        print("No attendance yet.")
        return
    present = sum(r[2] == "Present" for r in records)
    percent = present / len(records) * 100
    print(f"Present: {present}  Absent: {len(records) - present}")
    print(f"Attendance: {percent:.1f}%")
    print("Status:", "Good" if percent >= 75 else "Low")


def add_salary():
    row = get_employee()
    if not row:
        return
    emp_id = employees.cell(row, 1).value
    month = ask_date("Month", "%Y-%m", "YYYY-MM")
    if any(r[0] == month and r[1] == emp_id for r in rows(salary)):
        print("Salary for this month already exists.")
        return
    basic = ask_amount("Basic salary")
    allow = ask_amount("Allowances")
    deduct = ask_amount("Deductions")
    net = basic + allow - deduct
    salary.append([month, emp_id, basic, allow, deduct, net])
    print(f"Net salary: {net:.2f}")
    save()


def salary_report():
    row = get_employee()
    if row:
        emp_id = employees.cell(row, 1).value
        show(SHEETS["Salary"], [r for r in rows(salary) if r[1] == emp_id])


MENU = [
    ("Dashboard", dashboard),
    ("Add employee", add_employee),
    ("View all employees", view_employees),
    ("Search employees", search_employees),
    ("Update employee", update_employee),
    ("Delete employee", delete_employee),
    ("Employee profile", profile),
    ("Mark attendance", mark_attendance),
    ("Attendance by date", attendance_by_date),
    ("Attendance summary", attendance_summary),
    ("Add salary", add_salary),
    ("Salary report", salary_report),
]


def main():
    while True:
        print("\n===== EMPLOYEE MANAGEMENT SYSTEM =====")
        for number, (label, _) in enumerate(MENU, start=1):
            print(f"{number:2}. {label}")
        print(" 0. Exit")
        choice = input("Choose: ").strip()
        if choice == "0":
            break
        if choice.isdecimal() and 1 <= int(choice) <= len(MENU):
            # Clear only in a real terminal (not in Colab)
            if os.name == "nt" or os.environ.get("TERM"):
                os.system("cls" if os.name == "nt" else "clear")
            MENU[int(choice) - 1][1]()
        else:
            print("Invalid choice.")


if __name__ == "__main__":
    main()
