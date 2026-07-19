import pdfplumber
import re
import os
import sqlite3
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, session, Response
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.layout import Layout, ManualLayout
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
from copy import deepcopy
import json
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from io import BytesIO

persistent_access_messages = []

app = Flask(__name__)
app.secret_key = "supersecretkey"
UPLOAD_FOLDER = "Uploads"
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
ALLOWED_EXTENSIONS = {"pdf"}

if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

# Database setup
def init_db():
    with sqlite3.connect("results.db") as conn:
        cursor = conn.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS admins (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL
            )
        ''')
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS results (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                file_path TEXT NOT NULL,
                students TEXT NOT NULL,
                subject_headers TEXT NOT NULL,
                faculty_data TEXT NOT NULL,
                external_marks_subjects TEXT NOT NULL
            )
        ''')
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS chat_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                result_id INTEGER,
                sender TEXT NOT NULL,
                message TEXT NOT NULL,
                timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (result_id) REFERENCES results(id) ON DELETE CASCADE
            )
        ''')
        cursor.execute("SELECT username FROM admins WHERE username = ?", ("admin",))
        if not cursor.fetchone():
            cursor.execute("INSERT INTO admins (username, password) VALUES (?, ?)",
                          ("admin", generate_password_hash("admin123")))
        conn.commit()

init_db()

class AppState:
    def __init__(self):
        self.state = "greeting"
        self.collected_data = {
            "input_file": None,
            "output_file": None,
            "result_name": None,
            "faculty_data": {},
            "external_marks_subjects": {},
            "subjects_to_process": []
        }
        self.students = []
        self.subject_headers = []
        self.current_subject_index = 0
        self.total_pass_percentage = None
        self.messages = []
        self.access_messages = []
        self.raw_text = ""
        self.history = []
        self.current_result_id = None  # Track the current result being added/updated
        # Update-specific fields
        self.update_state = "select_result"
        self.update_result_id = None
        self.update_students = []
        self.update_subjects = []

    def reset(self):
        self.state = "greeting"
        self.collected_data = {
            "input_file": None,
            "output_file": None,
            "result_name": None,
            "faculty_data": {},
            "external_marks_subjects": {},
            "subjects_to_process": []
        }
        self.students = []
        self.subject_headers = []
        self.current_subject_index = 0
        self.total_pass_percentage = None
        self.messages = []
        self.raw_text = ""
        self.history = []
        self.current_result_id = None

    def reset_update(self):
        self.update_state = "select_result"
        self.update_result_id = None
        self.update_students = []
        self.update_subjects = []
        self.messages = []
        self.current_result_id = None

    def add_message(self, sender, message, access_mode=False, update_mode=False):
        if access_mode:
            self.access_messages.append((sender, message))
        else:
            self.messages.append((sender, message))
            # Store in database if associated with a result
            if self.current_result_id:
                with sqlite3.connect("results.db") as conn:
                    cursor = conn.cursor()
                    cursor.execute('''
                        INSERT INTO chat_history (result_id, sender, message)
                        VALUES (?, ?, ?)
                    ''', (self.current_result_id, sender, message))
                    conn.commit()

    def get_messages(self, access_mode=False, update_mode=False):
        return self.access_messages if access_mode else self.messages

    def save_state(self):
        state_copy = {
            "state": self.state,
            "collected_data": deepcopy(self.collected_data),
            "students": deepcopy(self.students),
            "subject_headers": self.subject_headers[:],
            "current_subject_index": self.current_subject_index,
            "total_pass_percentage": self.total_pass_percentage,
            "messages": self.messages[:],
            "raw_text": self.raw_text,
            "current_result_id": self.current_result_id
        }
        self.history.append(state_copy)

    def undo(self):
        if self.history:
            prev_state = self.history.pop()
            self.state = prev_state["state"]
            self.collected_data = prev_state["collected_data"]
            self.students = prev_state["students"]
            self.subject_headers = prev_state["subject_headers"]
            self.current_subject_index = prev_state["current_subject_index"]
            self.total_pass_percentage = prev_state["total_pass_percentage"]
            self.messages = prev_state["messages"]
            self.raw_text = prev_state["raw_text"]
            self.current_result_id = prev_state["current_result_id"]
            # Delete last messages from database
            if self.current_result_id:
                with sqlite3.connect("results.db") as conn:
                    cursor = conn.cursor()
                    cursor.execute('''
                        DELETE FROM chat_history WHERE result_id = ? AND id = (
                            SELECT MAX(id) FROM chat_history WHERE result_id = ?
                        )
                    ''', (self.current_result_id, self.current_result_id))
                    conn.commit()
            return True
        return False

app_state = AppState()

def generate_summary_pdf(summary_text):
    buffer = BytesIO()
    c = canvas.Canvas(buffer, pagesize=letter)
    c.setFont("Helvetica", 12)
    text = c.beginText(40, 750)
    text.setFont("Helvetica-Bold", 14)
    text.textLine("Statistics Summary")
    text.setFont("Helvetica", 12)
    text.textLine("")
    for line in summary_text.split("\n"):
        text.textLine(line)
    c.drawText(text)
    c.showPage()
    c.save()
    buffer.seek(0)
    return buffer

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS

def extract_text_from_pdf(pdf_path):
    text = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text.append(page_text)
    except Exception as e:
        app_state.add_message("System", f"Error reading PDF: {str(e)}")
    return "\n".join(text)

def clean_text(text):
    text = re.sub(r"\n+", "\n", text)
    text = re.sub(r"\s+", " ", text.strip())
    return text

def extract_revaluation_data(text):
    students = []
    subjects = []
    subject_dict = {}

    # Split into student blocks based on USN
    student_blocks = re.split(r"(?=(?:University Seat Number|USN)\s*[:\-\s]*[\w\d]+)", text, flags=re.IGNORECASE)
    
    for block in student_blocks:
        if not block.strip():
            continue

        student_info = {}
        
        # Extract USN
        usn_match = re.search(r"(?:University Seat Number|USN)\s*[:\-\s]*([\w\d]{6,12})", block, re.IGNORECASE)
        if not usn_match:
            continue
        student_info["USN"] = usn_match.group(1).strip().upper()

        # Extract Name
        name_match = re.search(r"(?:Student Name|Name)\s*[:\-\s]+([A-Za-z\s\.]+?)(?=\s*(?:Semester|Subject|\d|USN|University|$))", block, re.IGNORECASE)
        student_info["Name"] = name_match.group(1).strip() if name_match else ""

        # Extract Semester
        semester_match = re.search(r"Semester\s*[:\-\s]+(\d+)", block, re.IGNORECASE)
        student_info["Semester"] = semester_match.group(1).strip() if semester_match else "N/A"

        # Extract subject data, capturing RV Marks explicitly
        subject_lines = re.findall(
            r"(\w{2}\w*\d{2,3}[A-Z]?)\s+([A-Za-z\s\-\(\)]+?)\s+(\d{1,3})\s+(\d{1,3})\s+[PFAXW]\s+(\d{1,3})\s+[PFAXW]\s+\d{1,3}\s+[PFAXW]",
            block, re.IGNORECASE
        )
        
        subjects_data = {}
        for code, name, internal, old_marks, rv_marks in subject_lines:
            subject_name = f"{code.strip()} - {name.strip()}"
            subjects_data[subject_name] = {
                "Internal": internal,
                "External": rv_marks,  # Use RV Marks as External
                "Total": str(int(internal) + int(rv_marks))
            }
            if subject_name not in subject_dict:
                subject_dict[subject_name] = True
                subjects.append(subject_name)
        
        if subjects_data:
            student_info["Subjects"] = subjects_data
            students.append(student_info)

    students.sort(key=lambda x: x["USN"])
    subjects.sort()
    return students, subjects

def extract_subjects_automatically(text):
    subject_pattern = r"(\w{2,4}\d{2,3}[A-Z]?)\s+([A-Za-z\s\-\(\)]+?)(?=\s*\d{1,3}\s+\d{1,3}\s+\d{1,3}\s+[PFAXW]|$)"
    matches = re.findall(subject_pattern, text, re.IGNORECASE)
    subjects = [f"{code.strip()} - {name.strip()}" for code, name in matches]
    seen = set()
    unique_subjects = [s for s in subjects if not (s in seen or seen.add(s))]
    return unique_subjects if unique_subjects else []

def extract_student_details(text, subjects_to_process):
    students = []
    student_blocks = re.split(r"(?:University Seat Number|USN)\s*[:\-\s]+", text, flags=re.IGNORECASE)
    
    if len(student_blocks) <= 1:
        return students
    
    for block in student_blocks[1:]:
        student_info = {}
        usn_match = re.search(r"^\s*([\w\d]{6,12})", block.strip())
        name_match = re.search(r"(?:Student Name|Name)\s*[:\-\s]+([A-Za-z\s\.]+?)(?=\s*(?:Semester|Subject|\d|USN|University|$))", block, re.IGNORECASE)
        semester_match = re.search(r"Semester\s*[:\-\s]+(\d+)", block, re.IGNORECASE)
        
        if usn_match and name_match:
            student_info["USN"] = usn_match.group(1).strip().upper()
            student_info["Name"] = name_match.group(1).strip()
            student_info["Semester"] = semester_match.group(1).strip() if semester_match else "N/A"
            
            subjects = {}
            for subject in subjects_to_process:
                subject_code = subject.split(' - ')[0]
                pattern = re.compile(
                    rf"{re.escape(subject_code)}\s+.*?(\d{{1,3}})\s+(\d{{1,3}})\s+(\d{{1,3}})\s+[PFAXW]",
                    re.IGNORECASE
                )
                match = pattern.search(block)
                if match:
                    internal, external, total = match.groups()
                    subjects[subject] = {
                        "Internal": internal,
                        "External": external,
                        "Total": total
                    }
                else:
                    subjects[subject] = {
                        "Internal": "N/A",
                        "External": "N/A",
                        "Total": "N/A"
                    }
            
            student_info["Subjects"] = subjects
            students.append(student_info)
    
    students.sort(key=lambda x: x["USN"])
    return students

def calculate_student_metrics(students, external_marks_subjects):
    for student in students:
        total_marks = 0
        max_possible_marks = 0
        
        for subject, marks in student["Subjects"].items():
            internal = int(marks["Internal"]) if marks["Internal"].isdigit() else 0
            max_internal = 50
            
            if external_marks_subjects.get(subject, False):
                if marks["External"].isdigit():
                    external = int(marks["External"])
                    max_external = 50
                    total_marks += internal + external
                    max_possible_marks += max_internal + max_external
                else:
                    total_marks += internal
                    max_possible_marks += max_internal
            else:
                total_marks += internal
                max_possible_marks += max_internal
                marks["External"] = "N/A"
                marks["Total"] = str(internal)
        
        percentage = round((total_marks / max_possible_marks) * 100, 2) if max_possible_marks else 0.0
        sgpa = round((percentage / 10) + 0.75, 2)
        student["Total Marks"] = total_marks
        student["Percentage"] = f"{percentage}%"
        student["SGPA"] = sgpa
        
        has_fail = any(
            (marks["Internal"].isdigit() and int(marks["Internal"]) < 18) or  
            (external_marks_subjects.get(sub, False) and marks["External"].isdigit() and int(marks["External"]) < 18)  
            for sub, marks in student["Subjects"].items()
        )
        
        if has_fail:
            student["Class"] = "Fail"
        elif percentage >= 70:
            student["Class"] = "FCD"
        elif percentage >= 60:
            student["Class"] = "FC"
        else:
            student["Class"] = "SC"
        
        backlog_subjects = [
            sub for sub, marks in student["Subjects"].items() if  
            (marks["Internal"].isdigit() and int(marks["Internal"]) < 18) or  
            (external_marks_subjects.get(sub, False) and marks["External"].isdigit() and int(marks["External"]) < 18) 
        ]
        student["Backlog Subjects"] = ", ".join(backlog_subjects) if backlog_subjects else "None"
        student["Failed Subjects Count"] = len(backlog_subjects)

def auto_adjust_column_width(ws, total_rows, total_cols, name_column_idx=None):
    for col in range(1, total_cols + 1):
        column_letter = get_column_letter(col)
        max_length = 0
        for row in range(1, total_rows + 1):
            cell_value = ws.cell(row=row, column=col).value
            if cell_value is not None:
                cell_str = str(cell_value)
                cell_length = len(cell_str)
                max_length = max(max_length, cell_length)
        adjusted_width = max_length * 1.2 + 3
        if name_column_idx is not None and col == name_column_idx:
            adjusted_width = max(adjusted_width, 20)
        else:
            adjusted_width = min(max(adjusted_width, 8), 40)
        ws.column_dimensions[column_letter].width = adjusted_width
        if name_column_idx is not None and col == name_column_idx:
            for row in range(1, total_rows + 1):
                cell = ws.cell(row=row, column=col)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

def generate_excel(students, faculty_dict, external_marks_subjects, output_file):
    wb = Workbook()
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    bold_font = Font(bold=True)
    
    ws1 = wb.active
    ws1.title = "Student Results"
    if not students:
        wb.save(output_file)
        return False
    
    subject_headers = app_state.subject_headers
    header_row1 = ["Sl. No", "USN", "Name"] + [sub for sub in subject_headers for _ in range(3)] + ["Total Marks", "Percentage", "SGPA", "Class", "Backlog Subjects"]
    header_row2 = ["", "", ""] + ["Internal", "External", "Total"] * len(subject_headers) + ["", "", "", "", ""]
    ws1.append(header_row1)
    ws1.append(header_row2)
    
    merge_columns = [1, 2, 3, 4 + len(subject_headers) * 3, 5 + len(subject_headers) * 3, 6 + len(subject_headers) * 3, 7 + len(subject_headers) * 3, 8 + len(subject_headers) * 3]
    for col in merge_columns:
        ws1.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        ws1.cell(row=1, column=col).alignment = Alignment(horizontal="center", vertical="center")
    
    for row in ws1.iter_rows(min_row=1, max_row=2):
        for cell in row:
            cell.font = bold_font
            cell.border = thin_border
    
    for col_index in range(4, 4 + len(subject_headers) * 3, 3):
        ws1.merge_cells(start_row=1, start_column=col_index, end_row=1, end_column=col_index + 2)
        ws1.cell(row=1, column=col_index).alignment = Alignment(horizontal="center", vertical="center")
    
    green_fill = PatternFill(start_color="1DC73E", end_color="1DC73E", fill_type="solid")
    red_fill = PatternFill(start_color="EF3C52", end_color="EF3C52", fill_type="solid")
    
    for i, student in enumerate(students, start=1):
        row = [i, student["USN"], student["Name"]]
        for subject in subject_headers:
            marks = student["Subjects"].get(subject, {"Internal": "N/A", "External": "N/A", "Total": "N/A"})
            row.extend([marks["Internal"], marks["External"], marks["Total"]])
        row.extend([student["Total Marks"], student["Percentage"], student["SGPA"], student["Class"], student["Backlog Subjects"]])
        ws1.append(row)
        
        for col_idx, subject in enumerate(subject_headers):
            if subject in student["Subjects"]:
                marks = student["Subjects"][subject]
                if marks["Internal"].isdigit() and int(marks["Internal"]) < 18:
                    ws1.cell(row=i+2, column=4 + (col_idx * 3)).fill = red_fill
                if external_marks_subjects.get(subject, False) and marks["External"].isdigit() and int(marks["External"]) < 18:
                    ws1.cell(row=i+2, column=5 + (col_idx * 3)).fill = red_fill
                if marks["Total"].isdigit() and int(marks["Total"]) > 89:
                    ws1.cell(row=i+2, column=6 + (col_idx * 3)).fill = green_fill
    
    total_rows1 = 2 + len(students)
    total_cols1 = 3 + (len(subject_headers) * 3) + 5
    for row in ws1.iter_rows(min_row=1, max_row=total_rows1, min_col=1, max_col=total_cols1):
        for cell in row:
            cell.border = thin_border
    auto_adjust_column_width(ws1, total_rows1, total_cols1, name_column_idx=3)

    ws2 = wb.create_sheet(title="Subject Summary")
    ws2.append(["Sl No", "Subject Name", "Total Number of Students Appeared", "Passed", "Failed", "Faculty Handled", "Topper USN", "Topper Name", "Topper Marks", "%"])
    ws2.merge_cells(start_row=1, start_column=7, end_row=1, end_column=9)
    ws2.cell(row=1, column=7).value = "Subject Topper"
    ws2.cell(row=1, column=7).alignment = Alignment(horizontal="center", vertical="center")
    
    subject_stats = {}
    for student in students:
        for subject, marks in student["Subjects"].items():
            if subject not in subject_stats:
                subject_stats[subject] = {
                    "appeared": 0,
                    "passed": 0,
                    "failed": 0,
                    "toppers": [],
                    "max_marks": 0
                }
            if marks["Internal"].isdigit():
                subject_stats[subject]["appeared"] += 1
                total = int(marks["Total"]) if marks["Total"].isdigit() else 0
                internal = int(marks["Internal"])
                external = int(marks["External"]) if external_marks_subjects.get(subject, False) and marks["External"].isdigit() else 0
                if internal >= 18 and (not external_marks_subjects.get(subject, False) or external >= 18):
                    subject_stats[subject]["passed"] += 1
                    if total > subject_stats[subject]["max_marks"]:
                        subject_stats[subject]["max_marks"] = total
                        subject_stats[subject]["toppers"] = [(student["USN"], student["Name"], total)]
                    elif total == subject_stats[subject]["max_marks"]:
                        subject_stats[subject]["toppers"].append((student["USN"], student["Name"], total))
                else:
                    subject_stats[subject]["failed"] += 1
    
    current_row = 2
    for i, (subject, stats) in enumerate(subject_stats.items(), start=1):
        percentage = round((stats["passed"] / stats["appeared"]) * 100, 2) if stats["appeared"] > 0 else 0.0
        ws2.cell(row=current_row, column=1, value=i)
        ws2.cell(row=current_row, column=2, value=subject)
        ws2.cell(row=current_row, column=3, value=stats["appeared"])
        ws2.cell(row=current_row, column=4, value=stats["passed"])
        ws2.cell(row=current_row, column=5, value=stats["failed"])
        ws2.cell(row=current_row, column=6, value=faculty_dict.get(subject, "Unknown"))
        ws2.cell(row=current_row, column=10, value=f"{percentage}%")
        if stats["toppers"]:
            usns = ", ".join(topper[0] for topper in stats["toppers"])
            names = ", ".join(topper[1] for topper in stats["toppers"])
            marks = stats["max_marks"]
            ws2.cell(row=current_row, column=7, value=usns)
            ws2.cell(row=current_row, column=8, value=names)
            ws2.cell(row=current_row, column=9, value=marks)
        current_row += 1
    
    total_rows_summary = current_row - 1
    total_cols_summary = 10
    for row in ws2.iter_rows(min_row=1, max_row=total_rows_summary, min_col=1, max_col=total_cols_summary):
        for cell in row:
            cell.font = bold_font
            cell.border = thin_border
    for cell in ws2[1]:
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    ws2.append([])
    toppers_start_row = total_rows_summary + 2
    ws2.append(["Toppers", "USN", "Name", "Marks", "Percentage", "SGPA"])
    
    marks_to_students = {}
    for student in sorted(students, key=lambda x: x["Total Marks"], reverse=True):
        marks = student["Total Marks"]
        if marks not in marks_to_students:
            marks_to_students[marks] = []
        marks_to_students[marks].append(student)
    
    top_entries = []
    student_count = 0
    for marks in sorted(marks_to_students.keys(), reverse=True):
        students_with_marks = marks_to_students[marks]
        top_entries.append((marks, students_with_marks))
        student_count += len(students_with_marks)
        if student_count >= 3:
            break
    
    current_row = toppers_start_row + 1
    for marks, students_with_marks in top_entries:
        usns = ", ".join(student["USN"] for student in students_with_marks)
        names = ", ".join(student["Name"] for student in students_with_marks)
        percentage = students_with_marks[0]["Percentage"]
        sgpa = students_with_marks[0]["SGPA"]
        ws2.append(["", usns, names, marks, percentage, sgpa])
        current_row += 1
    
    ws2.merge_cells(start_row=toppers_start_row, start_column=1, end_row=current_row - 1, end_column=1)
    ws2.cell(row=toppers_start_row, column=1).alignment = Alignment(horizontal="center", vertical="center")
    total_rows_toppers = current_row - 1
    total_cols_toppers = 6
    for row in ws2.iter_rows(min_row=toppers_start_row, max_row=total_rows_toppers, min_col=1, max_col=total_cols_toppers):
        for cell in row:
            cell.font = bold_font
            cell.border = thin_border
    for cell in ws2[toppers_start_row]:
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    ws2.append([])
    class_stats_start_row = total_rows_toppers + 2
    fcd_count = sum(1 for s in students if s["Class"] == "FCD")
    fc_count = sum(1 for s in students if s["Class"] == "FC")
    sc_count = sum(1 for s in students if s["Class"] == "SC")
    total_passes = sum(1 for s in students if s["Class"] != "Fail")
    total_failures = sum(1 for s in students if s["Class"] == "Fail")
    class_stats = [
        ["No. of First Class with Dist", fcd_count],
        ["No. of First Class", fc_count],
        ["No. of Second Class", sc_count],
        ["Total Passes", total_passes],
        ["Total Failures", total_failures]
    ]
    for stat in class_stats:
        ws2.append(stat)
    total_rows_class_stats = class_stats_start_row + 4
    for row in ws2.iter_rows(min_row=class_stats_start_row, max_row=total_rows_class_stats, min_col=1, max_col=2):
        for cell in row:
            cell.font = bold_font
            cell.border = thin_border
    
    if total_failures >= 0:
        failed_stats_start_row = class_stats_start_row
        ws2.cell(row=failed_stats_start_row, column=4).value = "Failed Statistics"
        failed_counts = {}
        for student in students:
            if student["Class"] == "Fail":
                num_failed = student["Failed Subjects Count"]
                failed_counts[num_failed] = failed_counts.get(num_failed, 0) + 1
        for i, (num_failed, count) in enumerate(sorted(failed_counts.items()), start=1):
            ws2.cell(row=failed_stats_start_row + i, column=4).value = f"Failed in {num_failed} subjects"
            ws2.cell(row=failed_stats_start_row + i, column=5).value = count
        total_rows_failed_stats = failed_stats_start_row + len(failed_counts)
        for row in ws2.iter_rows(min_row=failed_stats_start_row, max_row=total_rows_failed_stats, min_col=4, max_col=5):
            for cell in row:
                cell.font = bold_font
                cell.border = thin_border
        ws2.cell(row=failed_stats_start_row, column=4).alignment = Alignment(horizontal="center", vertical="center")
        ws2.merge_cells(start_row=failed_stats_start_row, start_column=4, end_row=failed_stats_start_row, end_column=5)
    
    # Calculate total passed students and total pass percentage
    total_students = len(students)
    total_passed = sum(1 for s in students if s["Class"] != "Fail")
    total_pass_percentage = round((total_passed / total_students) * 100, 2) if total_students > 0 else 0.0

    # Calculate subject-wise pass percentages for bar chart
    subject_pass_percentages = []
    for subject, stats in subject_stats.items():
        percentage = round((stats["passed"] / stats["appeared"]) * 100, 2) if stats["appeared"] > 0 else 0.0
        subject_pass_percentages.append(percentage)

    # Define chart_row for bar chart placement
    chart_row = total_rows_class_stats + 5

    # Prepare data for bar chart
    pass_percentages = subject_pass_percentages
    subjects = list(subject_stats.keys())
    modified_subjects = [f"{subject} - {percentage}%" for subject, percentage in zip(subjects, pass_percentages)]
    chart_data_start_col = 2
    chart_data_start_row = chart_row
    for i, (subject, percentage) in enumerate(zip(modified_subjects, pass_percentages)):
        ws2.cell(row=chart_data_start_row + i, column=chart_data_start_col, value=subject)
        ws2.cell(row=chart_data_start_row + i, column=chart_data_start_col + 1, value=percentage)

    # Create bar chart
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = f"\n\nPass Percentage: {total_pass_percentage}%"
    chart.y_axis.title = "Pass Percentage\n\n"
    chart.x_axis.title = "\nSubjects"
    chart.y_axis.scaling.max = 100.0
    chart.y_axis.majorUnit = 10.0
    data = Reference(ws2, min_col=chart_data_start_col + 1, min_row=chart_data_start_row, max_row=chart_data_start_row + len(pass_percentages) - 1)
    categories = Reference(ws2, min_col=chart_data_start_col, min_row=chart_data_start_row, max_row=chart_data_start_row + len(modified_subjects) - 1)
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(categories)
    chart.gapWidth = 70
    colors = ["1E90FF", "FF4500", "32CD32", "FF69B4", "8A2BE2", "FFD700", "00CED1"]
    for j in range(len(pass_percentages)):
        dp = DataPoint(idx=j)
        dp.graphicalProperties.solidFill = colors[j % len(colors)]
        chart.series[0].dPt.append(dp)
    chart.layout = Layout(ManualLayout(x=0.05, y=0.05, w=0.55, h=0.7))
    chart.width = 25
    chart.height = 18
    ws2.add_chart(chart, f"B{chart_row}")
    auto_adjust_column_width(ws2, ws2.max_row, total_cols_summary, name_column_idx=2)

    ws3 = wb.create_sheet(title="Failure Statistics")
    ws3.append(["Failure Statistics"] + [""] * 4)
    ws3.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
    ws3.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(row=1, column=1).font = bold_font
    ws3.cell(row=1, column=1).border = thin_border
    
    ws3.append(["Sl No", "USN", "Name", "Backlog Subjects", "Failed Subject Count"])
    failed_students = [student for student in students if student["Class"] == "Fail"]
    for i, student in enumerate(failed_students, start=1):
        row = [i, student["USN"], student["Name"], student["Backlog Subjects"], student["Failed Subjects Count"]]
        ws3.append(row)
    
    total_rows3 = 2 + len(failed_students)
    total_cols3 = 5
    for row in ws3.iter_rows(min_row=1, max_row=total_rows3, min_col=1, max_col=total_cols3):
        for cell in row:
            cell.font = bold_font
            cell.border = thin_border
    for cell in ws3[2]:
        cell.alignment = Alignment(horizontal="center", vertical="center")
    auto_adjust_column_width(ws3, total_rows3, total_cols3, name_column_idx=3)

    wb.save(output_file)
    return total_pass_percentage

def store_result_in_db(result_name, output_file, students, subject_headers, faculty_data, external_marks_subjects):
    with sqlite3.connect("results.db") as conn:
        cursor = conn.cursor()
        cursor.execute('''
            INSERT INTO results (name, file_path, students, subject_headers, faculty_data, external_marks_subjects)
            VALUES (?, ?, ?, ?, ?, ?)
        ''', (
            result_name,
            output_file,
            json.dumps(students),
            json.dumps(subject_headers),
            json.dumps(faculty_data),
            json.dumps(external_marks_subjects)
        ))
        result_id = cursor.lastrowid
        conn.commit()
    return result_id

def update_result_in_db(result_id, result_name, output_file, students, subject_headers, faculty_data, external_marks_subjects):
    with sqlite3.connect("results.db") as conn:
        cursor = conn.cursor()
        cursor.execute('''
            UPDATE results SET name = ?, file_path = ?, students = ?, subject_headers = ?, faculty_data = ?, external_marks_subjects = ?
            WHERE id = ?
        ''', (
            result_name,
            output_file,
            json.dumps(students),
            json.dumps(subject_headers),
            json.dumps(faculty_data),
            json.dumps(external_marks_subjects),
            result_id
        ))
        conn.commit()

def get_chat_history():
    with sqlite3.connect("results.db") as conn:
        cursor = conn.cursor()
        cursor.execute('''
            SELECT r.id, r.name, ch.sender, ch.message, ch.timestamp
            FROM results r
            LEFT JOIN chat_history ch ON r.id = ch.result_id
            ORDER BY r.id, ch.timestamp
        ''')
        rows = cursor.fetchall()
        history = {}
        for row in rows:
            result_id, result_name, sender, message, timestamp = row
            if result_id not in history:
                history[result_id] = {"name": result_name, "messages": []}
            if sender and message:
                history[result_id]["messages"].append({"sender": sender, "message": message, "timestamp": timestamp})
        return history

def delete_chat_history(result_id):
    with sqlite3.connect("results.db") as conn:
        cursor = conn.cursor()
        cursor.execute("DELETE FROM chat_history WHERE result_id = ?", (result_id,))
        conn.commit()

def get_all_results():
    with sqlite3.connect("results.db") as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, name FROM results")
        return cursor.fetchall()

def get_result_by_id(result_id):
    with sqlite3.connect("results.db") as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM results WHERE id = ?", (result_id,))
        result = cursor.fetchone()
        if result:
            return {
                "id": result[0],
                "name": result[1],
                "file_path": result[2],
                "students": json.loads(result[3]),
                "subject_headers": json.loads(result[4]),
                "faculty_data": json.loads(result[5]),
                "external_marks_subjects": json.loads(result[6])
            }
        return None

def delete_result(result_id):
    with sqlite3.connect("results.db") as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT file_path FROM results WHERE id = ?", (result_id,))
        result = cursor.fetchone()
        if result and os.path.exists(result[0]):
            os.remove(result[0])
        cursor.execute("DELETE FROM results WHERE id = ?", (result_id,))
        conn.commit()

def merge_student_data(existing_students, new_students, subject_headers, external_marks_subjects):
    # Create a dictionary for quick lookup of existing students
    student_dict = {student["USN"]: deepcopy(student) for student in existing_students}
    
    # Update or add students based on revaluation data
    for new_student in new_students:
        usn = new_student["USN"]
        if usn in student_dict:
            existing_student = student_dict[usn]
            # Update Name only if existing name is "Unknown" or empty and new name is valid
            new_name = new_student.get("Name", "").strip()
            if (existing_student["Name"] in ["", "Unknown"]) and new_name and new_name != "Unknown":
                existing_student["Name"] = new_name
            # Update Semester if provided
            existing_student["Semester"] = new_student.get("Semester", existing_student["Semester"])
            
            # Update only the subjects present in the revaluation data
            for subject, marks in new_student["Subjects"].items():
                if subject in subject_headers:
                    existing_student["Subjects"][subject] = {
                        "Internal": marks["Internal"],
                        "External": marks["External"],
                        "Total": marks["Total"]
                    }
        else:
            # Add new student with only revaluation subjects
            new_entry = {
                "USN": usn,
                "Name": new_student.get("Name", "").strip() or "Unknown",
                "Semester": new_student.get("Semester", "N/A"),
                "Subjects": {}
            }
            # Initialize only the revaluation subjects for new students
            for subject in subject_headers:
                if subject in new_student["Subjects"]:
                    new_entry["Subjects"][subject] = new_student["Subjects"][subject]
                else:
                    # For non-revaluation subjects, use placeholders to avoid affecting existing data
                    new_entry["Subjects"][subject] = {
                        "Internal": "0",
                        "External": "0" if external_marks_subjects.get(subject, False) else "N/A",
                        "Total": "0"
                    }
            student_dict[usn] = new_entry
    
    # Ensure all students have all subject_headers, preserving existing data
    for student in student_dict.values():
        for subject in subject_headers:
            if subject not in student["Subjects"]:
                student["Subjects"][subject] = {
                    "Internal": "0",
                    "External": "0" if external_marks_subjects.get(subject, False) else "N/A",
                    "Total": "0"
                }
    
    updated_students = list(student_dict.values())
    updated_students.sort(key=lambda x: x["USN"])
    return updated_students

def process_query(query, students=None, subject_headers=None, external_marks_subjects=None, faculty_data=None):
    query = query.lower().strip()
    
    # If no specific students or headers provided, query all results in the database
    if not students or not subject_headers:
        results = get_all_results()
        if not results:
            return "No results available in the database."
        
        responses = []
        for result_id, result_name in results:
            result_data = get_result_by_id(result_id)
            if result_data:
                response = process_query(
                    query,
                    result_data["students"],
                    result_data["subject_headers"],
                    result_data["external_marks_subjects"],
                    result_data["faculty_data"]
                )
                # Only include responses with valid data
                if not response.startswith("No student or subject found"):
                    responses.append(f"{result_name}: {response}")
        
        if responses:
            return "\n\n".join(responses)
        return f"No student or subject found matching '{query}' across all results."

    if not students:
        return "No student data available."

    # Helper function to find a single student by name or USN
    def find_student(query):
        for student in students:
            name_parts = student["Name"].lower().split()
            for part in name_parts:
                if part == query or part.startswith(query):
                    return student
            if query in student["USN"].lower():
                return student
        return None

    # Helper function to format student details dynamically based on available headers
    def format_student_details(student, specific_field=None):
        response = f"Details for {student['Name']} (USN: {student['USN']}):\n"
        response += f"- Semester: {student['Semester']}\n"
        
        # Include subject details if no specific field is requested
        if not specific_field:
            response += "Subjects:\n"
            for subject in subject_headers:
                if subject in student["Subjects"]:
                    marks = student["Subjects"][subject]
                    external_str = f", External: {marks['External']}" if external_marks_subjects.get(subject, False) and marks["External"] != "N/A" else ""
                    response += f"  - {subject}: Internal: {marks['Internal']}{external_str}, Total: {marks['Total']}\n"
                else:
                    response += f"  - {subject}: N/A\n"
        
        # Include all relevant student metrics dynamically
        metrics = ["Total Marks", "Percentage", "SGPA", "Class", "Backlog Subjects"]
        for metric in metrics:
            if specific_field and metric.lower() != specific_field.lower():
                continue
            if metric in student:
                response += f"- {metric}: {student[metric]}\n"
        
        return response.strip()

    # Try to find a single student
    student = find_student(query)
    if student:
        # Check for specific field requests (e.g., SGPA, percentage)
        specific_field = None
        if "sgpa" in query or "cgpa" in query:
            specific_field = "SGPA"
        elif "percentage" in query:
            specific_field = "Percentage"
        elif "total marks" in query:
            specific_field = "Total Marks"
        elif "class" in query:
            specific_field = "Class"
        elif "backlog" in query or "failed subjects" in query:
            specific_field = "Backlog Subjects"
        
        return format_student_details(student, specific_field)

    # Natural language patterns for student lookup
    student_patterns = [
        r"tell me about (?:student|a specific student)?\s*([\w\s]+|[\w\d]+)",
        r"what (?:can you tell me about|are the details of) (?:student)?\s*([\w\s]+|[\w\d]+)",
        r"i want to know more about (?:student details|student)\s*([\w\s]+|[\w\d]+)",
        r"give me the student record for\s*([\w\s]+|[\w\d]+)",
        r"who is (?:student)?\s*([\w\s]+|[\w\d]+) and what are their results",
        r"show me the details for (?:student)?\s*([\w\s]+|[\w\d]+)",
        r"i need information on (?:a particular student|student)\s*([\w\s]+|[\w\d]+)",
        r"can you (?:quickly )?look up (?:student)?\s*([\w\s]+|[\w\d]+) for me",
        r"please tell me about (?:student)?\s*([\w\s]+|[\w\d]+)",
        r"find me information on (?:student)?\s*([\w\s]+|[\w\d]+)",
        # Patterns for specific field queries
        r"(?:sgpa|cgpa|percentage|total marks|class|backlog|failed subjects) of (?:student)?\s*([\w\s]+|[\w\d]+)"
    ]

    # Check for natural language student lookup
    for pattern in student_patterns:
        match = re.search(pattern, query, flags=re.IGNORECASE)
        if match:
            identifier = match.group(1).strip().lower()
            student = find_student(identifier)
            if student:
                specific_field = None
                if "sgpa" in query or "cgpa" in query:
                    specific_field = "SGPA"
                elif "percentage" in query:
                    specific_field = "Percentage"
                elif "total marks" in query:
                    specific_field = "Total Marks"
                elif "class" in query:
                    specific_field = "Class"
                elif "backlog" in query or "failed subjects" in query:
                    specific_field = "Backlog Subjects"
                return format_student_details(student, specific_field)
            break

    # Logic for specific subject queries (allowing partial matches)
    subject_match = None
    for sub in subject_headers:
        if sub.lower() in query:
            subject_match = sub
            break

    if subject_match and not any(kw in query for kw in ["marks", "external", "internal", "failure", "top", "in", "for"]):
        subject_stats = {"appeared": 0, "passed": 0, "failed": 0, "topper": None, "max_marks": 0}
        for student in students:
            if subject_match in student["Subjects"]:
                marks = student["Subjects"][subject_match]
                if marks["Internal"].isdigit():
                    subject_stats["appeared"] += 1
                    total = int(marks["Total"]) if marks["Total"].isdigit() else 0
                    internal = int(marks["Internal"])
                    external = int(marks["External"]) if external_marks_subjects.get(subject_match, False) and marks["External"].isdigit() else 0
                    if internal >= 18 and (not external_marks_subjects.get(subject_match, False) or external >= 18):
                        subject_stats["passed"] += 1
                        if total > subject_stats["max_marks"]:
                            subject_stats["max_marks"] = total
                            subject_stats["topper"] = (student["USN"], student["Name"], total)
                    else:
                        subject_stats["failed"] += 1
        percentage = round((subject_stats["passed"] / subject_stats["appeared"]) * 100, 2) if subject_stats["appeared"] > 0 else 0.0
        response = f"Details for {subject_match}:\n"
        response += f"- Total Students Appeared: {subject_stats['appeared']}\n"
        response += f"- Passed: {subject_stats['passed']}\n"
        response += f"- Failed: {subject_stats['failed']}\n"
        response += f"- Pass Percentage: {percentage}%\n"
        response += f"- Faculty: {faculty_data.get(subject_match, 'Unknown')}\n"
        if subject_stats["topper"]:
            usn, name, marks = subject_stats["topper"]
            response += f"- Topper: {name} (USN: {usn}) with {marks} marks"
        return response

    # Handle marks, external, internal queries with partial subject matching
    student = find_student(query)
    if any(kw in query for kw in ["marks", "external", "internal"]) and student:
        subject_match_in_query = re.search(r"(?:in|for)\s+([\w\s\d\-]+)$", query)
        if subject_match_in_query:
            subject_part = subject_match_in_query.group(1).strip().lower()
            found_subject = None
            for full_subject in subject_headers:
                if subject_part in full_subject.lower():
                    found_subject = full_subject
                    break
            if found_subject:
                if found_subject in student["Subjects"]:
                    marks = student["Subjects"][found_subject]
                    if "external" in query and external_marks_subjects.get(found_subject, False):
                        return f"External marks of {student['Name']} (USN: {student['USN']}) in {found_subject}: {marks['External']}"
                    elif "internal" in query:
                        return f"Internal marks of {student['Name']} (USN: {student['USN']}) in {found_subject}: {marks['Internal']}"
                    else:
                        external_str = f", External: {marks['External']}" if external_marks_subjects.get(found_subject, False) and marks["External"] != "N/A" else ""
                        return f"Marks of {student['Name']} (USN: {student['USN']}) in {found_subject}: Internal: {marks['Internal']}{external_str}, Total: {marks['Total']}"
                return f"Marks for {found_subject} are N/A for {student['Name']} (USN: {student['USN']})."
            return f"Subject containing '{subject_part}' not found."
        else:
            response = f"Marks for {student['Name']} (USN: {student['USN']}):\n"
            for subject in subject_headers:
                if subject in student["Subjects"]:
                    marks = student["Subjects"][subject]
                    external_str = f", External: {marks['External']}" if external_marks_subjects.get(subject, False) and marks["External"] != "N/A" else ""
                    response += f"- {subject}: Internal: {marks['Internal']}{external_str}, Total: {marks['Total']}\n"
                else:
                    response += f"- {subject}: N/A\n"
            return response

    # Top performer in a subject (allowing partial subject match)
    if "top" in query:
        subject_match_in_query = re.search(r"top\s+(?:in|for)\s+([\w\s\d\-]+)", query, re.IGNORECASE)
        if subject_match_in_query:
            subject_part = subject_match_in_query.group(1).strip().lower()
            found_subject = None
            for full_subject in subject_headers:
                if subject_part in full_subject.lower():
                    found_subject = full_subject
                    break
            if found_subject:
                subject_stats = {"topper": None, "max_marks": 0}
                for student in students:
                    if found_subject in student["Subjects"]:
                        marks = student["Subjects"][found_subject]
                        total = int(marks["Total"]) if marks["Total"].isdigit() else 0
                        if total > subject_stats["max_marks"]:
                            subject_stats["max_marks"] = total
                            subject_stats["topper"] = (student["USN"], student["Name"], total)
                if subject_stats["topper"]:
                    usn, name, marks = subject_stats["topper"]
                    return f"Topper in {found_subject}: {name} (USN: {usn}) with {marks} marks"
                return f"No topper data available for {found_subject}."
            return f"Subject containing '{subject_part}' not found."

    if "failure" in query or "backlog" in query:
        if student:
            return f"Backlog Subjects for {student['Name']} (USN: {student['USN']}): {student['Backlog Subjects']}"
        else:
            failed_students = [s for s in students if s["Class"] == "Fail"]
            if not failed_students:
                return "No students failed."
            response = "Failed Students:\n"
            for student in failed_students:
                response += f"- {student['Name']} (USN: {student['USN']}): {student['Backlog Subjects']}\n"
            return response

    # Check for a general subject match if no student-related query was successful
    subject_match_only = None
    for sub in subject_headers:
        if sub.lower() in query:
            subject_match_only = sub
            break

    if subject_match_only:
        subject_stats = {"appeared": 0, "passed": 0, "failed": 0, "topper": None, "max_marks": 0}
        for student in students:
            if subject_match_only in student["Subjects"]:
                marks = student["Subjects"][subject_match_only]
                if marks["Internal"].isdigit():
                    subject_stats["appeared"] += 1
                    total = int(marks["Total"]) if marks["Total"].isdigit() else 0
                    internal = int(marks["Internal"])
                    external = int(marks["External"]) if external_marks_subjects.get(subject_match_only, False) and marks["External"].isdigit() else 0
                    if internal >= 18 and (not external_marks_subjects.get(subject_match_only, False) or external >= 18):
                        subject_stats["passed"] += 1
                        if total > subject_stats["max_marks"]:
                            subject_stats["max_marks"] = total
                            subject_stats["topper"] = (student["USN"], student["Name"], total)
                    else:
                        subject_stats["failed"] += 1
        percentage = round((subject_stats["passed"] / subject_stats["appeared"]) * 100, 2) if subject_stats["appeared"] > 0 else 0.0
        response = f"Details for {subject_match_only}:\n"
        response += f"- Total Students Appeared: {subject_stats['appeared']}\n"
        response += f"- Passed: {subject_stats['passed']}\n"
        response += f"- Failed: {subject_stats['failed']}\n"
        response += f"- Pass Percentage: {percentage}%\n"
        response += f"- Faculty: {faculty_data.get(subject_match_only, 'Unknown')}\n"
        if subject_stats["topper"]:
            usn, name, marks = subject_stats["topper"]
            response += f"- Topper: {name} (USN: {usn}) with {marks} marks"
        return response

    return f"No student or subject found matching '{query}'."

@app.route("/", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        user_type = request.form.get("user_type")
        if user_type == "user":
            session["user_type"] = "user"
            app_state.messages = []
            app_state.access_messages = []
            return redirect(url_for("user_dashboard"))
        elif user_type == "admin":
            username = request.form.get("username")
            password = request.form.get("password")
            with sqlite3.connect("results.db") as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT password FROM admins WHERE username = ?", (username,))
                result = cursor.fetchone()
                if result and check_password_hash(result[0], password):
                    session["user_type"] = "admin"
                    session["username"] = username
                    return redirect(url_for("admin_dashboard"))
                else:
                    flash("Invalid username or password")
                    return redirect(url_for("login"))
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/admin_dashboard", methods=["GET", "POST"])
def admin_dashboard():
    if session.get("user_type") != "admin":
        return redirect(url_for("login"))
    
    if request.method == "POST":
        action = request.form.get("action")
        if action == "add_result":
            app_state.reset()
            app_state.state = "request_result_name"
            app_state.add_message("System", "Please enter the name for this result (e.g., Semester 5 Results):")
            return redirect(url_for("admin_chatbot"))
        elif action == "update_result":
            results = get_all_results()
            if not results:
                flash("No results available to update.")
                return redirect(url_for("admin_dashboard"))
            app_state.reset_update()
            app_state.update_state = "select_result"
            app_state.add_message("System", "Please select a result to update from the dropdown below.")
            return redirect(url_for("update_result"))
        elif action == "delete_result":
            results = get_all_results()
            if not results:
                flash("No results available to delete.")
                return redirect(url_for("admin_dashboard"))
            return redirect(url_for("delete_results"))
        elif action == "download_results":
            results = get_all_results()
            if not results:
                flash("No results available to download.")
                return redirect(url_for("admin_dashboard"))
            return redirect(url_for("download_results"))
        elif action == "access_result":
            results = get_all_results()
            if not results:
                flash("No results available to access.")
                return redirect(url_for("admin_dashboard"))
            app_state.state = "access_results"
            if not persistent_access_messages:
                persistent_access_messages.append(("System", "Ask me anything"))
            return redirect(url_for("admin_chatbot"))
        elif action == "delete_chat_history":
            result_id = request.form.get("result_id")
            if result_id:
                delete_chat_history(result_id)
                flash(f"Chat history for result deleted successfully.")
            else:
                flash("Error: No result selected.")
            return redirect(url_for("admin_dashboard"))
    
    chat_history = {}
    results = get_all_results()
    for result_id, result_name in results:
        stats = generate_stats_summary_for_result(result_id)
        chat_history[result_id] = {"name": result_name, "stats": stats}
    
    return render_template("admin_dashboard.html", username=session.get("username"), chat_history=chat_history)

@app.route("/admin_profile", methods=["GET", "POST"])
def admin_profile():
    if session.get("user_type") != "admin":
        return redirect(url_for("login"))
    
    if request.method == "POST":
        action = request.form.get("action")
        with sqlite3.connect("results.db") as conn:
            cursor = conn.cursor()
            if action == "update_username":
                new_username = request.form.get("new_username").strip()
                if not new_username:
                    flash("Username cannot be empty.")
                else:
                    cursor.execute("SELECT username FROM admins WHERE username = ?", (new_username,))
                    if cursor.fetchone():
                        flash("Username already exists.")
                    else:
                        cursor.execute("UPDATE admins SET username = ? WHERE username = ?",
                                      (new_username, session["username"]))
                        session["username"] = new_username
                        conn.commit()
                        flash("Username updated successfully.")
            elif action == "update_password":
                old_password = request.form.get("old_password")
                new_password = request.form.get("new_password")
                confirm_password = request.form.get("confirm_password")
                cursor.execute("SELECT password FROM admins WHERE username = ?", (session["username"],))
                result = cursor.fetchone()
                if not result:
                    flash("Admin account not found.")
                elif not check_password_hash(result[0], old_password):
                    flash("Incorrect old password.")
                elif new_password != confirm_password:
                    flash("New password and confirm password do not match.")
                elif not new_password:
                    flash("New password cannot be empty.")
                else:
                    cursor.execute("UPDATE admins SET password = ? WHERE username = ?",
                                  (generate_password_hash(new_password), session["username"]))
                    conn.commit()
                    flash("Password updated successfully.")
    
    return render_template("admin_dashboard.html", username=session.get("username"))

# Add at the top of app.py, after imports
persistent_access_messages = []

# Add this new function before the route definitions
def generate_stats_summary_for_result(result_id):
    result_data = get_result_by_id(result_id)
    if not result_data:
        return "Result not found."
    
    students = result_data["students"]
    fcd_count = sum(1 for s in students if s["Class"] == "FCD")
    fc_count = sum(1 for s in students if s["Class"] == "FC")
    sc_count = sum(1 for s in students if s["Class"] == "SC")
    total_passes = fcd_count + fc_count + sc_count
    total_failures = sum(1 for s in students if s["Class"] == "Fail")
    total_students = len(students)
    
    summary = "Statistics Summary:\n"
    summary += f"- Total Students: {total_students}\n"
    summary += f"- Total Passes: {total_passes}\n"
    summary += f"- Total Failures: {total_failures}\n"
    summary += f"- First Class with Distinction (FCD): {fcd_count}\n"
    summary += f"- First Class (FC): {fc_count}\n"
    summary += f"- Second Class (SC): {sc_count}\n"
    
    if total_students > 0:
        pass_percentage = round((total_passes / total_students) * 100, 2)
        summary += f"- Overall Pass Percentage: {pass_percentage}%\n"
    
    toppers = sorted(students, key=lambda x: x["Total Marks"], reverse=True)[:3]
    if toppers:
        summary += "Toppers:\n"
        for i, topper in enumerate(toppers, 1):
            summary += f"  {i}. {topper['Name']} (USN: {topper['USN']}) - {topper['Total Marks']} marks ({topper['Percentage']})\n"
    
    return summary

@app.route("/admin_chatbot", methods=["GET", "POST"])
def admin_chatbot():
    if session.get("user_type") != "admin":
        return redirect(url_for("login"))
    
    if request.method == "POST":
        if app_state.state == "access_results":
            if "reset" in request.form:
                global persistent_access_messages
                persistent_access_messages = []
                return redirect(url_for("admin_chatbot"))
                
            user_input = request.form.get("query", "").strip()
            if user_input:
                persistent_access_messages.append(("You", user_input))
                results = get_all_results()
                responses = []
                for result_id, _ in results:
                    result_data = get_result_by_id(result_id)
                    if result_data:
                        response = process_query(
                            user_input,
                            result_data["students"],
                            result_data["subject_headers"],
                            result_data["external_marks_subjects"],
                            result_data["faculty_data"]
                        )
                        # Only append valid student details
                        if not response.startswith("No student or subject found") and "Details for" in response:
                            responses.append(f"{result_data['name']}: {response}")
                if responses:
                    persistent_access_messages.append(("System", "\n\n".join(responses)))
                else:
                    persistent_access_messages.append(("System", "No relevant student data found for your query."))
            return redirect(url_for("admin_chatbot"))
        
        # [Rest of the admin_chatbot route remains unchanged]
        
        if "undo" in request.form:
            if app_state.undo():
                app_state.add_message("System", "Last input undone.")
            else:
                app_state.add_message("System", "Nothing to undo.")
            return redirect(url_for("admin_chatbot"))

        app_state.save_state()
        
        if "edit_subject" in request.form:
            index = int(request.form["edit_subject"])
            new_name = request.form.get(f"edit_name_{index}", "").strip()
            if new_name and 0 <= index < len(app_state.collected_data["subjects_to_process"]):
                app_state.collected_data["subjects_to_process"][index] = new_name
                app_state.add_message("System", f"Updated subject to '{new_name}'")
            else:
                app_state.add_message("System", "Invalid subject name.")
            return redirect(url_for("admin_chatbot"))
        
        if "delete_subject" in request.form:
            index = int(request.form["delete_subject"])
            if 0 <= index < len(app_state.collected_data["subjects_to_process"]):
                deleted = app_state.collected_data["subjects_to_process"].pop(index)
                app_state.add_message("System", f"Deleted subject '{deleted}'")
            else:
                app_state.add_message("System", "Invalid subject index.")
            return redirect(url_for("admin_chatbot"))
        
        if "add_subject" in request.form:
            new_subject = request.form.get("new_subject", "").strip()
            if new_subject:
                if new_subject in app_state.collected_data["subjects_to_process"]:
                    app_state.add_message("System", f"Subject '{new_subject}' already exists.")
                else:
                    app_state.collected_data["subjects_to_process"].append(new_subject)
                    app_state.add_message("System", f"Added subject '{new_subject}'")
            else:
                app_state.add_message("System", "Subject name cannot be empty.")
            return redirect(url_for("admin_chatbot"))
        
        if app_state.state == "completed" and "query" in request.form:
            user_input = request.form.get("query", "").strip()
            result_id = request.form.get("result_id", "")
            if user_input:
                app_state.add_message("You", user_input)
                if result_id:
                    result_data = get_result_by_id(result_id)
                    if result_data:
                        response = process_query(
                            user_input,
                            result_data["students"],
                            result_data["subject_headers"],
                            result_data["external_marks_subjects"],
                            result_data["faculty_data"]
                        )
                        app_state.add_message("System", response)
                    else:
                        app_state.add_message("System", "Invalid result selected.")
                else:
                    response = process_query(
                        user_input,
                        app_state.students,
                        app_state.subject_headers,
                        app_state.collected_data["external_marks_subjects"],
                        app_state.collected_data["faculty_data"]
                    )
                    app_state.add_message("System", response)
            return redirect(url_for("admin_chatbot"))
        
        if app_state.state == "modify_subjects" and request.form.get("input_text") == "proceed":
            app_state.add_message("You", "proceed")
            app_state.subject_headers = app_state.collected_data["subjects_to_process"]
            app_state.students = extract_student_details(app_state.raw_text, app_state.subject_headers)
            if not app_state.students:
                app_state.add_message("System", "No student data found for the specified subjects.")
                app_state.reset()
                app_state.state = "request_result_name"
                app_state.add_message("System", "Please enter the name for this result:")
                return redirect(url_for("admin_chatbot"))
            
            app_state.add_message("System", "Select the subjects that do NOT have external marks by checking the boxes below, then click Proceed.")
            app_state.state = "collect_external_info"
            return redirect(url_for("admin_chatbot"))
        
        user_input = request.form.get("input_text", "").strip()
        if user_input:
            app_state.add_message("You", user_input)

        if app_state.state == "request_result_name":
            if not user_input:
                app_state.add_message("System", "Please enter a valid result name.")
                return redirect(url_for("admin_chatbot"))
            app_state.collected_data["result_name"] = user_input
            app_state.state = "request_file"
            app_state.add_message("System", "Please upload your exam result file (PDF).")
        
        elif app_state.state == "request_file":
            if "file" not in request.files:
                flash("No file part")
                return redirect(url_for("admin_chatbot"))
            file = request.files["file"]
            if file.filename == "":
                flash("No selected file")
                return redirect(url_for("admin_chatbot"))
            if file and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                file_path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
                file.save(file_path)
                app_state.collected_data["input_file"] = file_path
                try:
                    if filename.lower().endswith(".pdf"):
                        text = extract_text_from_pdf(file_path)
                    app_state.raw_text = clean_text(text)
                    app_state.collected_data["subjects_to_process"] = extract_subjects_automatically(app_state.raw_text)
                    if not app_state.collected_data["subjects_to_process"]:
                        app_state.add_message("System", "No subjects could be automatically extracted. Please check the file format.")
                        app_state.reset()
                        app_state.state = "request_result_name"
                        app_state.add_message("System", "Please enter the name for this result:")
                        return redirect(url_for("admin_chatbot"))
                    
                    app_state.add_message("System", "Extracted subjects. You can edit, delete, or add subjects below.")
                    app_state.state = "modify_subjects"
                except Exception as e:
                    app_state.add_message("System", f"Error processing file: {str(e)}")
                    return redirect(url_for("admin_chatbot"))

        elif app_state.state == "collect_external_info":
            for subject in app_state.subject_headers:
                app_state.collected_data["external_marks_subjects"][subject] = True
            
            no_external_subjects = request.form.getlist("no_external_subjects")
            for subject in no_external_subjects:
                if subject in app_state.subject_headers:
                    app_state.collected_data["external_marks_subjects"][subject] = False
            
            app_state.add_message("You", "Submitted external marks selection")
            
            calculate_student_metrics(app_state.students, app_state.collected_data["external_marks_subjects"])
            app_state.state = "request_output_file"
            app_state.add_message("System", "What would you like to name the output Excel file? (e.g., results.xlsx)")

        elif app_state.state == "request_output_file":
            if not user_input:
                app_state.add_message("System", "Please enter a valid file name.")
                return redirect(url_for("admin_chatbot"))
            output_file = user_input if user_input.endswith(".xlsx") else user_input + ".xlsx"
            app_state.collected_data["output_file"] = os.path.join(app.config["UPLOAD_FOLDER"], output_file)
            app_state.current_subject_index = 0
            app_state.state = "collect_faculty_data"
            if app_state.subject_headers:
                app_state.add_message("System", f"Who was the faculty for {app_state.subject_headers[app_state.current_subject_index]}?")
            else:
                app_state.add_message("System", "No subjects found to process. Skipping to data generation.")
                app_state.state = "process_data"

        elif app_state.state == "collect_faculty_data":
            faculty_name = f"Prof. {user_input}" if user_input else "Prof. Unknown"
            if app_state.subject_headers:
                app_state.collected_data["faculty_data"][app_state.subject_headers[app_state.current_subject_index]] = faculty_name
                app_state.current_subject_index += 1
                if app_state.current_subject_index < len(app_state.subject_headers):
                    app_state.add_message("System", f"Who was the faculty for {app_state.subject_headers[app_state.current_subject_index]}?")
                else:
                    app_state.state = "process_data"
                    app_state.add_message("System", "Processing the data and generating the Excel file now...")
                    try:
                        app_state.total_pass_percentage = generate_excel(
                            app_state.students,
                            app_state.collected_data["faculty_data"],
                            app_state.collected_data["external_marks_subjects"],
                            app_state.collected_data["output_file"]
                        )
                        app_state.current_result_id = store_result_in_db(
                            app_state.collected_data["result_name"],
                            app_state.collected_data["output_file"],
                            app_state.students,
                            app_state.subject_headers,
                            app_state.collected_data["faculty_data"],
                            app_state.collected_data["external_marks_subjects"]
                        )
                        app_state.state = "completed"
                        stats_summary = generate_stats_summary()
                        app_state.add_message("System", f"Success! Excel file saved as {os.path.basename(app_state.collected_data['output_file'])}.")
                        app_state.add_message("System", stats_summary)
                        app_state.add_message("System", "Excel file generated. Download below. To access result info, go to the 'Access Result' section.")
                    except Exception as e:
                        app_state.add_message("System", f"Error generating Excel file: {str(e)}")
                        app_state.state = "request_result_name"
                        return redirect(url_for("admin_chatbot"))

        elif app_state.state == "completed":
            if "download" in request.form:
                return send_file(app_state.collected_data["output_file"], as_attachment=True)
            elif "download_pdf" in request.form:
                stats_summary = generate_stats_summary()
                pdf_buffer = generate_summary_pdf(stats_summary)
                return Response(
                    pdf_buffer,
                    mimetype='application/pdf',
                    headers={'Content-Disposition': 'attachment;filename=summary.pdf'}
                )
            elif "return" in request.form:
                app_state.reset()
                return redirect(url_for("admin_dashboard"))

    results = get_all_results()
    messages = persistent_access_messages if app_state.state == "access_results" else app_state.get_messages()
    return render_template(
        "admin_chatbot.html",
        messages=messages,
        state=app_state.state,
        history_exists=len(app_state.history) > 0,
        subjects=app_state.collected_data["subjects_to_process"] if app_state.state == "modify_subjects" else [],
        results=results if app_state.state == "completed" else [],
        subject_headers=app_state.subject_headers if app_state.state == "collect_external_info" else []
    )

# Modified update_result route to preserve existing subject headers
@app.route("/update_result", methods=["GET", "POST"])
def update_result():
    if session.get("user_type") != "admin":
        return redirect(url_for("login"))
    
    if request.method == "POST":
        if "undo" in request.form:
            app_state.messages = app_state.messages[:-2] if len(app_state.messages) >= 2 else []
            app_state.update_state = "select_result"
            app_state.add_message("System", "Action undone. Please select a result to update.")
            return redirect(url_for("update_result"))

        # Handle subject actions
        if "edit_update_subject" in request.form:
            index = int(request.form["edit_update_subject"])
            new_name = request.form.get(f"edit_update_name_{index}", "").strip()
            if new_name and 0 <= index < len(app_state.update_subjects):
                old_name = app_state.update_subjects[index]
                app_state.update_subjects[index] = new_name
                for student in app_state.update_students:
                    if old_name in student["Subjects"]:
                        student["Subjects"][new_name] = student["Subjects"].pop(old_name)
                app_state.add_message("System", f"Updated subject from '{old_name}' to '{new_name}'")
            else:
                app_state.add_message("System", "Invalid subject name.")
            return redirect(url_for("update_result"))
        
        if "delete_update_subject" in request.form:
            index = int(request.form["delete_update_subject"])
            if 0 <= index < len(app_state.update_subjects):
                deleted = app_state.update_subjects.pop(index)
                for student in app_state.update_students:
                    if deleted in student["Subjects"]:
                        del student["Subjects"][deleted]
                app_state.add_message("System", f"Deleted subject '{deleted}'")
            else:
                app_state.add_message("System", "Invalid subject index.")
            return redirect(url_for("update_result"))
        
        if "add_update_subject" in request.form:
            new_subject = request.form.get("new_update_subject", "").strip()
            if new_subject:
                if new_subject in app_state.update_subjects:
                    app_state.add_message("System", f"Subject '{new_subject}' already exists.")
                else:
                    app_state.update_subjects.append(new_subject)
                    app_state.add_message("System", f"Added subject '{new_subject}'")
                    for student in app_state.update_students:
                        student["Subjects"][new_subject] = {
                            "Internal": "0",
                            "External": "0",
                            "Total": "0"
                        }
            else:
                app_state.add_message("System", "Subject name cannot be empty.")
            return redirect(url_for("update_result"))
        
        # Handle USN actions
        if "edit_usn" in request.form:
            index = int(request.form["edit_usn"])
            new_usn = request.form.get(f"edit_usn_name_{index}", "").strip().upper()
            if new_usn and 0 <= index < len(app_state.update_students):
                old_usn = app_state.update_students[index]["USN"]
                if any(student["USN"] == new_usn for student in app_state.update_students if student["USN"] != old_usn):
                    app_state.add_message("System", f"USN '{new_usn}' already exists.")
                else:
                    app_state.update_students[index]["USN"] = new_usn
                    app_state.add_message("System", f"Updated USN from '{old_usn}' to '{new_usn}'")
            else:
                app_state.add_message("System", "Invalid USN.")
            return redirect(url_for("update_result"))
        
        if "delete_usn" in request.form:
            index = int(request.form["delete_usn"])
            if 0 <= index < len(app_state.update_students):
                deleted = app_state.update_students.pop(index)
                app_state.add_message("System", f"Deleted USN '{deleted['USN']}'")
            else:
                app_state.add_message("System", "Invalid USN index.")
            return redirect(url_for("update_result"))
        
        if "add_usn" in request.form:
            new_usn = request.form.get("new_usn", "").strip().upper()
            if new_usn:
                if any(student["USN"] == new_usn for student in app_state.update_students):
                    app_state.add_message("System", f"USN '{new_usn}' already exists.")
                else:
                    new_student = {
                        "USN": new_usn,
                        "Name": "Unknown",
                        "Semester": "N/A",
                        "Subjects": {subject: {"Internal": "0", "External": "0", "Total": "0"} for subject in app_state.update_subjects}
                    }
                    app_state.update_students.append(new_student)
                    app_state.add_message("System", f"Added USN '{new_usn}'")
            else:
                app_state.add_message("System", "USN cannot be empty.")
            return redirect(url_for("update_result"))
        
        if app_state.update_state == "confirm_data" and request.form.get("action") == "proceed":
            result_data = get_result_by_id(app_state.update_result_id)
            if result_data:
                # Merge revaluation subjects with existing subject headers
                existing_subjects = result_data["subject_headers"]
                revaluation_subjects = app_state.update_subjects
                app_state.subject_headers = list(set(existing_subjects + revaluation_subjects))
                app_state.subject_headers.sort()
                
                # Initialize external_marks_subjects
                app_state.collected_data["external_marks_subjects"] = result_data["external_marks_subjects"].copy()
                no_external_subjects = request.form.getlist("no_external_subjects")
                for subject in app_state.subject_headers:
                    if subject not in app_state.collected_data["external_marks_subjects"]:
                        app_state.collected_data["external_marks_subjects"][subject] = subject not in no_external_subjects
                    elif subject in no_external_subjects:
                        app_state.collected_data["external_marks_subjects"][subject] = False
                
                app_state.students = merge_student_data(
                    result_data["students"],
                    app_state.update_students,
                    app_state.subject_headers,
                    app_state.collected_data["external_marks_subjects"]
                )
                app_state.collected_data["faculty_data"] = result_data["faculty_data"].copy()
                for subject in app_state.subject_headers:
                    if subject not in app_state.collected_data["faculty_data"]:
                        app_state.collected_data["faculty_data"][subject] = "Prof. Unknown"
                app_state.collected_data["output_file"] = result_data["file_path"]
                
                calculate_student_metrics(app_state.students, app_state.collected_data["external_marks_subjects"])
                
                try:
                    app_state.total_pass_percentage = generate_excel(
                        app_state.students,
                        app_state.collected_data["faculty_data"],
                        app_state.collected_data["external_marks_subjects"],
                        app_state.collected_data["output_file"]
                    )
                    update_result_in_db(
                        app_state.update_result_id,
                        result_data["name"],
                        app_state.collected_data["output_file"],
                        app_state.students,
                        app_state.subject_headers,
                        app_state.collected_data["faculty_data"],
                        app_state.collected_data["external_marks_subjects"]
                    )
                    app_state.update_state = "completed"
                    stats_summary = generate_stats_summary_for_result(app_state.update_result_id)
                    app_state.add_message("System", f"Result updated successfully! Excel file updated at {os.path.basename(app_state.collected_data['output_file'])}.")
                    app_state.add_message("System", stats_summary)
                    app_state.add_message("System", "Excel file generated. Download below. To access result info,go to the 'Access Result' section.")
                except Exception as e:
                    app_state.add_message("System", f"Error updating result: {str(e)}")
                    app_state.update_state = "select_result"
                    app_state.add_message("System", "Please select a result to update from the dropdown below.")
            else:
                app_state.add_message("System", "Invalid result selected.")
                app_state.update_state = "select_result"
                app_state.add_message("System", "Please select a result to update from the dropdown below.")
            return redirect(url_for("update_result"))
        
        if app_state.update_state == "select_result":
            result_id = request.form.get("result_id")
            if result_id:
                result_data = get_result_by_id(result_id)
                if result_data:
                    app_state.update_result_id = result_id
                    app_state.current_result_id = result_id 
                    app_state.update_state = "upload_file"
                    app_state.add_message("System", "Please upload the revaluation result file (PDF).")
                else:
                    app_state.add_message("System", "Invalid result selected.")
            else:
                app_state.add_message("System", "Please select a result.")
            return redirect(url_for("update_result"))

        if app_state.update_state == "upload_file":
            if "file" not in request.files:
                flash("No file part")
                return redirect(url_for("update_result"))
            file = request.files["file"]
            if file.filename == "":
                flash("No selected file")
                return redirect(url_for("update_result"))
            if file and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                file_path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
                file.save(file_path)
                try:
                    if filename.lower().endswith(".pdf"):
                        text = extract_text_from_pdf(file_path)
                    app_state.raw_text = clean_text(text)
                    app_state.update_students, app_state.update_subjects = extract_revaluation_data(app_state.raw_text)
                    if not app_state.update_students or not app_state.update_subjects:
                        app_state.add_message("System", "No valid data extracted from the file. Please check the file format.")
                        app_state.update_state = "select_result"
                        app_state.add_message("System", "Please select a result to update from the dropdown below.")
                        return redirect(url_for("update_result"))
                    
                    app_state.add_message("System", "Extracted USNs and subjects. Review and edit below, select subjects without external marks, then proceed to update.")
                    app_state.update_state = "confirm_data"
                except Exception as e:
                    app_state.add_message("System", f"Error processing file: {str(e)}")
                    app_state.update_state = "select_result"
                    app_state.add_message("System", "Please select a result to update from the dropdown below.")
                return redirect(url_for("update_result"))

        if app_state.update_state == "completed":
            if "download" in request.form:
                return send_file(app_state.collected_data["output_file"], as_attachment=True)
            elif "download_pdf" in request.form:
                stats_summary = generate_stats_summary()
                pdf_buffer = generate_summary_pdf(stats_summary)
                return Response(
                    pdf_buffer,
                    mimetype='application/pdf',
                    headers={'Content-Disposition': 'attachment;filename=summary.pdf'}
                )
            elif "return" in request.form:
                app_state.reset_update()
                return redirect(url_for("admin_dashboard"))

    results = get_all_results()
    return render_template(
        "update_result.html",
        messages=app_state.get_messages(),
        state=app_state.update_state,
        results=results,
        update_students=app_state.update_students if app_state.update_state == "confirm_data" else [],
        update_subjects=app_state.update_subjects if app_state.update_state == "confirm_data" else []
    )

@app.route("/user_dashboard", methods=["GET", "POST"])
def user_dashboard():
    if session.get("user_type") != "user":
        session["user_type"] = "user"
        app_state.messages = []
    
    if request.method == "POST":
        user_input = request.form.get("input_text", "").strip()
        print(f"Received input: '{user_input}'")
        if user_input:
            app_state.add_message("You", user_input)
            results = get_all_results()
            responses = []
            for result_id, _ in results:
                result_data = get_result_by_id(result_id)
                if result_data:
                    response = process_query(
                        user_input,
                        result_data["students"],
                        result_data["subject_headers"],
                        result_data["external_marks_subjects"],
                        result_data["faculty_data"]
                    )
                    # Only append valid student details
                    if not response.startswith("No student or subject found") and "Details for" in response:
                        responses.append(f"{result_data['name']}: {response}")
            if responses:
                app_state.add_message("System", "\n\n".join(responses))
            else:
                app_state.add_message("System", "No relevant student data found for your query.")
        else:
            app_state.add_message("System", "Query cannot be empty. Please enter a valid query.")
    
    return render_template("user_dashboard.html", results=[], messages=app_state.messages)

@app.route("/download_results", methods=["GET", "POST"])
def download_results():
    if session.get("user_type") != "admin":
        return redirect(url_for("login"))
    
    if request.method == "POST":
        result_id = request.form.get("result_id")
        result_data = get_result_by_id(result_id)
        if result_data and os.path.exists(result_data["file_path"]):
            return send_file(result_data["file_path"], as_attachment=True)
        else:
            flash("Error: Excel file not found.")
            return redirect(url_for("download_results"))
    
    results = get_all_results()
    return render_template("download_results.html", results=results)

@app.route("/delete_results", methods=["GET", "POST"])
def delete_results():
    if session.get("user_type") != "admin":
        return redirect(url_for("login"))
    
    results = get_all_results()
    
    if request.method == "POST":
        result_id = request.form.get("result_id")
        if result_id:
            result_data = get_result_by_id(result_id)
            if result_data:
                delete_result(result_id)
                flash(f"Result '{result_data['name']}' deleted successfully.")
            else:
                flash("Error: Invalid result selected.")
        else:
            flash("Error: No result selected.")
        return redirect(url_for("delete_results"))
    
    return render_template("delete_results.html", results=results)

def generate_stats_summary():
    fcd_count = sum(1 for s in app_state.students if s["Class"] == "FCD")
    fc_count = sum(1 for s in app_state.students if s["Class"] == "FC")
    sc_count = sum(1 for s in app_state.students if s["Class"] == "SC")
    total_passes = fcd_count + fc_count + sc_count
    total_failures = sum(1 for s in app_state.students if s["Class"] == "Fail")
    total_students = len(app_state.students)
    
    summary = "Statistics Summary:\n"
    summary += f"- Total Students: {total_students}\n"
    summary += f"- Total Passes: {total_passes}\n"
    summary += f"- Total Failures: {total_failures}\n"
    summary += f"- First Class with Distinction (FCD): {fcd_count}\n"
    summary += f"- First Class (FC): {fc_count}\n"
    summary += f"- Second Class (SC): {sc_count}\n"
    
    if total_students > 0:
        pass_percentage = round((total_passes / total_students) * 100, 2)
        summary += f"- Overall Pass Percentage: {pass_percentage}%\n"
    
    toppers = sorted(app_state.students, key=lambda x: x["Total Marks"], reverse=True)[:3]
    if toppers:
        summary += "Toppers:\n"
        for i, topper in enumerate(toppers, 1):
            summary += f"  {i}. {topper['Name']} (USN: {topper['USN']}) - {topper['Total Marks']} marks ({topper['Percentage']})\n"
    
    return summary

@app.route("/download_stats_pdf", methods=["POST"])
def download_stats_pdf():
    if session.get("user_type") != "admin":
        return redirect(url_for("login"))
    
    result_id = request.form.get("result_id")
    result_data = get_result_by_id(result_id)
    if not result_data:
        flash("Result not found.")
        return redirect(url_for("admin_dashboard"))
    
    stats_summary = generate_stats_summary_for_result(result_id)
    pdf_buffer = generate_summary_pdf(stats_summary)
    result_name = result_data["name"].replace(" ", "_")  # Replace spaces with underscores for filename
    return Response(
        pdf_buffer,
        mimetype='application/pdf',
        headers={'Content-Disposition': f'attachment;filename={result_name}_stats.pdf'}
    )

if __name__ == "__main__":
    app.run(debug=True)