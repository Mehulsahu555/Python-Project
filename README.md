# Employee Management System

A simple menu-driven application built with Python and Excel to manage employee details, attendance and salaries.

## About the Project
It stores records in an Excel workbook. Users work through a terminal menu without editing Excel by hand.

## Features
1. **Dashboard:** total employees, attendance entries and salary entries.
2. **Employee management:** add, view, search, update, delete and view profiles.
3. **Attendance management:** mark Present or Absent, view by date, see percentage and status.
4. **Salary management:** add monthly salary, calculate net salary, view salary reports.

## Technologies Used
- Python
- OpenPyXL
- Excel (.xlsx)
- OS and Datetime modules

## Project Structure
```
Employee-Management-System/
├── mainfile.py
├── Employee.xlsx
└── README.md
```
`Employee.xlsx` is created automatically on the first run.

## How to Run
**Without installing Python (Google Colab):** open colab.research.google.com, upload `mainfile.py` in the Files panel, then run `%run mainfile.py` in a cell. Download `Employee.xlsx` before closing, because Colab deletes its files when the session ends.

**On your computer:** install Python from python.org, then run:
```
pip install openpyxl
python mainfile.py
```
