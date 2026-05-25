import pdfplumber
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# =========================
# CONFIGURATION
# =========================
TARGET_ADMISSION_YEAR = "22"
PDF_PATH = "input/result.pdf"
FACULTY_FILE = "faculty_mapping.txt"
OUTPUT_FILE = "output/KTU_Result_Analysis.xlsx"

FAIL_GRADES = {"F", "FE", "Absent", "Withheld"}
PASS_GRADES = {"S", "A+", "A", "B+", "B", "C+", "C", "D", "P"}
ALL_GRADES = ["S", "A+", "A", "B+", "B", "C+", "C", "D", "P", "F"]

# Branch mapping
BRANCH_MAP = {
    "CS": "Computer Science & Engineering",
    "EC": "Electronics & Communication Engineering",
    "ME": "Mechanical Engineering",
    "CE": "Civil Engineering",
    "EE": "Electrical & Electronics Engineering",
    "SF": "Safety & Fire Engineering"
}

# =========================
# HELPER FUNCTIONS
# =========================
def extract_admission_year(register_no):
    match = re.search(r"\d{2}", register_no)
    return match.group() if match else None

def extract_branch_code(register_no):
    """Extract branch code from register number (e.g., EKC22CS001 -> CS)"""
    match = re.search(r"[A-Z]+\d{2}([A-Z]{2,3})\d+", register_no)
    return match.group(1) if match else "UNKNOWN"

def get_branch_name(branch_code):
    return BRANCH_MAP.get(branch_code, branch_code)

def parse_subjects(subject_text):
    subjects = []
    for item in subject_text.split(","):
        item = item.strip()
        match = re.match(r"([A-Z0-9]+)\(([^)]+)\)", item)
        if match:
            subjects.append((match.group(1), match.group(2)))
    return subjects

def load_faculty_mapping(path):
    mapping = {}
    try:
        with open(path, "r") as f:
            for line in f:
                if "=" in line:
                    subject, faculty = line.split("=", 1)
                    mapping[subject.strip()] = faculty.strip()
    except FileNotFoundError:
        pass
    return mapping

def apply_excel_formatting(file_path):
    """Apply professional formatting to Excel file"""
    wb = load_workbook(file_path)
    
    # Define styles
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    
    branch_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    branch_font = Font(bold=True, color="FFFFFF", size=12)
    
    pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        
        # Format headers
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = thin_border
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            
            for cell in column:
                try:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
            
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Apply borders and alignment to all cells
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='left', vertical='center')
                
                # Color code PASS/FAIL
                if sheet_name == "Student_Wise_Result" and cell.column == ws.max_column:
                    if cell.value == "PASS":
                        cell.fill = pass_fill
                        cell.font = Font(bold=True, color="006100")
                    elif cell.value == "FAIL":
                        cell.fill = fail_fill
                        cell.font = Font(bold=True, color="9C0006")
        
        # Freeze first row
        ws.freeze_panes = "A2"
    
    wb.save(file_path)

# =========================
# LOAD FACULTY DATA
# =========================
faculty_map = load_faculty_mapping(FACULTY_FILE)

# =========================
# EXTRACT STUDENT DATA
# =========================
students = []

with pdfplumber.open(PDF_PATH) as pdf:
    for page in pdf.pages:
        text = page.extract_text()
        if not text:
            continue

        for line in text.split("\n"):
            line = line.strip()

            if re.match(r"^[A-Z]+[0-9]{2}[A-Z]+[0-9]+", line):
                parts = line.split(maxsplit=1)
                register_no = parts[0]

                if extract_admission_year(register_no) != TARGET_ADMISSION_YEAR:
                    continue

                branch_code = extract_branch_code(register_no)
                branch_name = get_branch_name(branch_code)

                subject_part = parts[1] if len(parts) > 1 else ""
                subjects = parse_subjects(subject_part)

                failed = sum(1 for _, g in subjects if g in FAIL_GRADES)
                overall = "PASS" if failed == 0 else "FAIL"

                students.append({
                    "Branch": branch_name,
                    "Branch Code": branch_code,
                    "Register Number": register_no,
                    "Student Name": "N/A",
                    "Subjects": ", ".join([f"{s}({g})" for s, g in subjects]),
                    "Failed Papers": failed,
                    "Overall Result": overall,
                    "_subjects_list": subjects
                })

# Sort by branch, then by register number
students.sort(key=lambda x: (x["Branch Code"], x["Register Number"]))

print(f"✅ Found {len(students)} students for admission year 20{TARGET_ADMISSION_YEAR}")

# =========================
# BRANCH-WISE SUMMARY
# =========================
branch_summary = {}
for s in students:
    branch = s["Branch"]
    if branch not in branch_summary:
        branch_summary[branch] = {"Total": 0, "Pass": 0, "Fail": 0}
    
    branch_summary[branch]["Total"] += 1
    if s["Overall Result"] == "PASS":
        branch_summary[branch]["Pass"] += 1
    else:
        branch_summary[branch]["Fail"] += 1

df_branch_summary = pd.DataFrame([
    {
        "Branch": branch,
        "Total Students": data["Total"],
        "Passed": data["Pass"],
        "Failed": data["Fail"],
        "Pass Percentage": round((data["Pass"] / data["Total"] * 100), 2) if data["Total"] else 0
    }
    for branch, data in branch_summary.items()
])

# =========================
# CLASS TOPPERS (Overall)
# =========================
sorted_students = sorted(
    students,
    key=lambda x: (x["Failed Papers"], x["Overall Result"] == "FAIL", x["Register Number"])
)

class_toppers = []
rank = 1
for s in sorted_students:
    if rank > 10 or s["Overall Result"] != "PASS":
        break
    class_toppers.append({
        "Rank": rank,
        "Register Number": s["Register Number"],
        "Branch": s["Branch"],
        "Student Name": s["Student Name"],
        "Failed Papers": s["Failed Papers"]
    })
    rank += 1

# =========================
# SUBJECT-WISE ANALYSIS (Overall)
# =========================
subject_analysis = {}

for s in students:
    for subject, grade in s["_subjects_list"]:
        if subject not in subject_analysis:
            subject_analysis[subject] = {
                "Appeared": 0,
                "Passed": 0,
                "Failed": 0,
                **{g: 0 for g in ALL_GRADES}
            }

        subject_analysis[subject]["Appeared"] += 1
        if grade in subject_analysis[subject]:
            subject_analysis[subject][grade] += 1

        if grade in FAIL_GRADES:
            subject_analysis[subject]["Failed"] += 1
        else:
            subject_analysis[subject]["Passed"] += 1

df_subjects = pd.DataFrame([
    {
        "Subject Code": subject,
        "Students Appeared": data["Appeared"],
        "Students Passed": data["Passed"],
        "Students Failed": data["Failed"],
        "Pass Percentage": round((data["Passed"] / data["Appeared"] * 100), 2) if data["Appeared"] else 0,
        **{g: data[g] for g in ALL_GRADES}
    }
    for subject, data in subject_analysis.items()
])

# =========================
# BRANCH-WISE SUBJECT ANALYSIS
# =========================
branch_subject_data = {}

for s in students:
    branch = s["Branch"]
    if branch not in branch_subject_data:
        branch_subject_data[branch] = {}
    
    for subject, grade in s["_subjects_list"]:
        if subject not in branch_subject_data[branch]:
            branch_subject_data[branch][subject] = {
                "Appeared": 0, "Passed": 0, "Failed": 0,
                **{g: 0 for g in ALL_GRADES}
            }
        
        branch_subject_data[branch][subject]["Appeared"] += 1
        if grade in branch_subject_data[branch][subject]:
            branch_subject_data[branch][subject][grade] += 1
        
        if grade in FAIL_GRADES:
            branch_subject_data[branch][subject]["Failed"] += 1
        else:
            branch_subject_data[branch][subject]["Passed"] += 1

# =========================
# FACULTY-WISE ANALYSIS
# =========================
faculty_analysis = []

for subject, data in subject_analysis.items():
    appeared = data["Appeared"]
    passed = data["Passed"]
    failed = data["Failed"]
    pass_percent = (passed / appeared * 100) if appeared else 0

    faculty_analysis.append({
        "Subject Code": subject,
        "Faculty Name": faculty_map.get(subject, "Not Assigned"),
        "Students Appeared": appeared,
        "Students Passed": passed,
        "Students Failed": failed,
        "Pass Percentage": round(pass_percent, 2)
    })

# =========================
# WRITE TO EXCEL
# =========================

# Remove internal helper column
for s in students:
    del s["_subjects_list"]
    del s["Branch Code"]

df_students = pd.DataFrame(students)
df_faculty = pd.DataFrame(faculty_analysis)
df_toppers = pd.DataFrame(class_toppers)

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    # Overall summary
    df_branch_summary.to_excel(writer, sheet_name="Branch_Summary", index=False)
    
    # All students (with branch grouping)
    df_students.to_excel(writer, sheet_name="All_Students", index=False)
    
    # Class toppers
    df_toppers.to_excel(writer, sheet_name="Class_Toppers", index=False)
    
    # Subject-wise (overall)
    df_subjects.to_excel(writer, sheet_name="Subject_Analysis_Overall", index=False)
    
    # Faculty-wise
    df_faculty.to_excel(writer, sheet_name="Faculty_Analysis", index=False)
    
    # Branch-wise sheets
    for branch, branch_students in pd.DataFrame(students).groupby("Branch"):
        safe_name = branch.replace(" & ", "_").replace(" ", "_")[:31]
        branch_students.to_excel(writer, sheet_name=f"Branch_{safe_name}", index=False)
    
    # Branch-wise subject analysis
    for branch, subjects_dict in branch_subject_data.items():
        df_branch_sub = pd.DataFrame([
            {
                "Subject Code": subject,
                "Appeared": data["Appeared"],
                "Passed": data["Passed"],
                "Failed": data["Failed"],
                "Pass %": round((data["Passed"] / data["Appeared"] * 100), 2) if data["Appeared"] else 0,
                **{g: data[g] for g in ALL_GRADES}
            }
            for subject, data in subjects_dict.items()
        ])
        
        safe_name = branch.replace(" & ", "_").replace(" ", "_")[:20]
        df_branch_sub.to_excel(writer, sheet_name=f"{safe_name}_Subjects", index=False)

# Apply formatting
apply_excel_formatting(OUTPUT_FILE)

print("\n✅ Excel file generated successfully with branch-wise analysis!")
print(f"📁 File location: {OUTPUT_FILE}")
print(f"📊 Total branches: {len(branch_summary)}")
print(f"📚 Sheets created: {len(branch_summary) * 2 + 5}")