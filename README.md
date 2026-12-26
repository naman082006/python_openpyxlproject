# 🎓 Student Management System

A simple and user-friendly **Student Management System** developed using Python and Excel. This project helps manage student details, attendance records, and examination marks through a menu-driven command-line interface.

## 📌 About the Project

The Student Management System is a Python-based application designed to make basic student record management easier.

It uses an Excel workbook to store student information, attendance, and marks. Users can perform different operations through a simple terminal menu without manually editing Excel records.

## ✨ Features

### 1. Dashboard
- View total number of students.
- View attendance entries.
- View marks entries.

### 2. Student Management
- Add new student records.
- View all students.
- Search students by roll number, name, class, or city.
- Update student information.
- Delete student records.
- View individual student profiles.

### 3. Attendance Management
- Mark students as Present or Absent.
- View attendance records by date.
- Check individual attendance summaries.
- Calculate attendance percentage.
- Display attendance status.

### 4. Marks Management
- Add examination marks.
- View student marks reports.
- Calculate total marks and percentage.
- Generate grades.
- Display examination results.

## 🛠️ Technologies Used

- **Python** – Main programming language.
- **OpenPyXL** – To create, read, update, and manage Excel files.
- **Excel (.xlsx)** – To store student records.
- **OS Module** – To clear the terminal screen.
- **Datetime Module** – To manage dates.

## 📂 Project Structure

```text
Student-Management-System/
│
├── mainfile.py
├── Student.xlsx
└── README.md
```

*Note: Student.xlsx is created automatically when the program runs for the first time.*

## ⚙️ Installation and Setup

### Step 1: Install Python

Download and install Python from:

https://www.python.org/downloads/


### Step 2: Open the Project Folder

```bash
cd Student-Management-System
```

### Step 3: Install Required Library

```bash
pip install openpyxl
```

### Step 4: Run the Project

```bash
py "mainfile.py"
```

## 🖥️ How to Use

1. Run the Python program.
2. Select an option from the main menu.
3. Open Student Management to manage student records.
4. Use Attendance Management to record attendance.
5. Use Marks Management to add marks and view results.
6. Press `1` to continue after completing an operation.
7. Select `0` to return to the previous menu or exit the application.

## 💾 Data Storage

All student information is stored in an Excel workbook named `Student.xlsx`.

The workbook contains three worksheets:

| Worksheet | Purpose |
|---|---|
| Student_info | Stores student details |
| Attendance | Stores attendance records |
| Marks | Stores examination marks |

## 📸 Screenshots

Add your project screenshots here:

- Main Menu
- Dashboard
- Student Management
- Attendance Management
- Marks Management

## 🎯 Project Objective

The main objective of this project is to understand Python programming concepts and develop a practical application for managing student records.

It demonstrates the use of functions, loops, conditional statements, file handling, data validation, and Excel operations.

## 👨‍💻 Developer

**Naman Jain**

BCA Student

