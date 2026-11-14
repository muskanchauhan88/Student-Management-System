# Student Management System

A Python-based **Student Management System** built using Streamlit, Pandas, and Excel. This application helps administrators manage student records, assignments, OJT reports, attendance, leave requests, and academic activities through an interactive web interface.

##  Project Overview

The Student Management System is designed to simplify academic administration by providing a centralized platform for managing student information and daily academic activities.

It allows administrators to manage student records, monitor attendance, receive assignments and OJT reports, review leave requests, and maintain organized academic records.

##  Key Features

###  Student Management
- Add new student records.
- Remove specific student records.
- Manage student information.
- Organize students by class and section.

###  Assignment & OJT Management
- Students can submit assignments to the administrator.
- Students can upload and submit OJT reports.
- Administrators can access submitted documents.
- Local file storage for uploaded submissions.

###  Attendance Management
- Maintain attendance records for individual classes and sections.
- Calculate student attendance percentages.
- Generate monthly attendance registers.
- Download attendance reports in Excel format.

###  Leave Management
- Students can submit leave requests.
- Administrators can manage leave requests.
- Maintain leave-related records.

###  Data Management & Reports
- Store student and academic records in Excel.
- Filter and process records using Pandas.
- Generate attendance summaries.
- Export formatted Excel reports.

###  Security
- Admin authentication.
- Password hashing using SHA-256.
- Securely store hashed admin credentials.

##  Technologies Used

| Category | Technology | Purpose |
|---|---|---|
| Core Language | Python 3 | Backend logic, validation, and business rules |
| Frontend & Web Framework | Streamlit | Interactive web interface, forms, tabs, and dialogs |
| Data Processing | Pandas | Data manipulation, filtering, and attendance calculations |
| Database & Storage | OpenPyXL | Excel workbook and worksheet management |
| Security | hashlib (SHA-256) | Password hashing and authentication |
| File Handling | pathlib, os, io | File storage and document handling |
| Date & Time | datetime, calendar | Date calculations, deadlines, and attendance tracking |

##  Excel Database Structure

The project uses an Excel workbook (`.xlsx`) to organize and maintain application data.

| Sheet Name | Purpose |
|---|---|
| Students | Stores student information |
| Assignments | Manages assignment submissions |
| Deadlines | Maintains assignment deadlines |
| Attendance | Stores attendance records |
| Leaves | Maintains student leave requests |
| Holidays | Stores holiday information |
| Settings | Stores application settings and admin credentials |

##  Installation & Setup

**1. Clone the repository**

```bash
git clone YOUR_GITHUB_REPOSITORY_URL
```

**2. Navigate to the project directory**

```bash
cd Student-Management-System
```

**3. Create a virtual environment (optional)**

```bash
python -m venv venv
```

**4. Activate the virtual environment**

Windows:

```bash
venv\Scripts\activate
```

**5. Install required libraries**

```bash
pip install streamlit pandas openpyxl
```

**6. Run the application**

```bash
streamlit run main.py
```

##  How It Works

1. The administrator logs into the application.
2. Student records can be added or removed.
3. Students submit assignments and OJT reports.
4. Students can send leave requests.
5. Attendance is maintained according to class and section.
6. Pandas processes attendance data and calculates percentages.
7. Attendance reports can be exported into Excel format.
8. Excel worksheets maintain organized application records.

##  Security & Data Storage

- Admin passwords are hashed using Python's `hashlib` library.
- Excel files are used for structured data storage.
- Student documents are stored locally.
- Input validation helps maintain data consistency.

##  Project Objectives

- Reduce manual academic record management.
- Simplify student information management.
- Improve attendance tracking.
- Make assignment and OJT report submissions easier.
- Provide organized Excel-based reporting.
- Create an interactive and user-friendly administration platform.

##  Future Improvements

- Role-based login for students and administrators.
- Email notifications for assignments and deadlines.
- Automated attendance notifications.
- PDF report generation.
- Cloud-based database integration.
- Student performance analytics and dashboards.

##  Author

**Muskan**

AI Application Developer | Python Programmer

---

⭐ If you find this project useful, don't forget to star the repository!

**Built with Python, Streamlit, Pandas, and OpenPyXL.**
