from flask import Flask, render_template_string, request, send_file, jsonify
import pdfplumber
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import os

app = Flask(__name__)

# Constants
FAIL_GRADES = {"F", "FE", "Absent", "Withheld"}
PASS_GRADES = {"S", "A+", "A", "B+", "B", "C+", "C", "D", "P"}
ALL_GRADES = ["S", "A+", "A", "B+", "B", "C+", "C", "D", "P", "F"]

BRANCH_MAP = {
    "CS": "Computer Science & Engineering",
    "EC": "Electronics & Communication Engineering",
    "ME": "Mechanical Engineering",
    "CE": "Civil Engineering",
    "EE": "Electrical & Electronics Engineering",
    "SF": "Safety & Fire Engineering"
}

# Helper functions
def extract_admission_year(register_no):
    match = re.search(r"\d{2}", register_no)
    return match.group() if match else None

def extract_branch_code(register_no):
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

def parse_student_data_csv(csv_content):
    """Parse CSV with student details: RegNo, Name, Admission Category, Day Scholar/Hostler"""
    student_details = {}
    lines = csv_content.strip().split('\n')
    
    for line in lines[1:]:  # Skip header
        parts = [p.strip() for p in line.split(',')]
        if len(parts) >= 4:
            reg_no = parts[0]
            student_details[reg_no] = {
                'name': parts[1],
                'admission_category': parts[2],
                'scholar_type': parts[3]
            }
    
    return student_details

def apply_excel_formatting(file_path):
    wb = load_workbook(file_path)
    
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    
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
            
            adjusted_width = min(max_length + 2, 40)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Apply borders and grade coloring
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Color code grades
                if cell.value in PASS_GRADES:
                    cell.fill = pass_fill
                    cell.font = Font(bold=True, color="006100")
                elif cell.value in FAIL_GRADES:
                    cell.fill = fail_fill
                    cell.font = Font(bold=True, color="9C0006")
        
        # Freeze first row
        ws.freeze_panes = "A2"
    
    wb.save(file_path)

def process_pdf(pdf_file, admission_year, faculty_mapping_text, student_data_csv):
    students = []
    faculty_map = {}
    student_details = {}
    
    # Parse faculty mapping
    if faculty_mapping_text:
        for line in faculty_mapping_text.strip().split('\n'):
            if '=' in line:
                subject, faculty = line.split('=', 1)
                faculty_map[subject.strip()] = faculty.strip()
    
    # Parse student details CSV
    if student_data_csv:
        student_details = parse_student_data_csv(student_data_csv)
    
    # Extract student data from PDF
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                line = line.strip()

                if re.match(r"^[A-Z]+[0-9]{2}[A-Z]+[0-9]+", line):
                    parts = line.split(maxsplit=1)
                    register_no = parts[0]

                    if extract_admission_year(register_no) != admission_year:
                        continue

                    branch_code = extract_branch_code(register_no)
                    branch_name = get_branch_name(branch_code)

                    subject_part = parts[1] if len(parts) > 1 else ""
                    subjects = parse_subjects(subject_part)

                    failed = sum(1 for _, g in subjects if g in FAIL_GRADES)
                    overall = "PASS" if failed == 0 else "FAIL"
                    
                    # Get student details from CSV or use defaults
                    details = student_details.get(register_no, {
                        'name': 'N/A',
                        'admission_category': 'N/A',
                        'scholar_type': 'N/A'
                    })

                    students.append({
                        "Branch": branch_name,
                        "Branch Code": branch_code,
                        "Register Number": register_no,
                        "Student Name": details['name'],
                        "Admission Category": details['admission_category'],
                        "Day Scholar/Hostler": details['scholar_type'],
                        "Failed Papers": failed,
                        "Overall Result": overall,
                        "_subjects_dict": {code: grade for code, grade in subjects}
                    })

    students.sort(key=lambda x: (x["Branch Code"], x["Register Number"]))
    
    # Get all unique subjects across all students
    all_subjects = set()
    for s in students:
        all_subjects.update(s["_subjects_dict"].keys())
    all_subjects = sorted(list(all_subjects))
    
    # Create register-style dataframes by branch
    branch_dataframes = {}
    
    for student in students:
        branch = student["Branch"]
        if branch not in branch_dataframes:
            branch_dataframes[branch] = []
        
        row_data = {
            "Sl No": len(branch_dataframes[branch]) + 1,
            "Register Number": student["Register Number"],
            "Student Name": student["Student Name"],
            "Admission Category": student["Admission Category"],
            "Day Scholar/Hostler": student["Day Scholar/Hostler"]
        }
        
        # Add each subject as a separate column
        for subject in all_subjects:
            row_data[subject] = student["_subjects_dict"].get(subject, "-")
        
        row_data["Failed Papers"] = student["Failed Papers"]
        row_data["Overall Result"] = student["Overall Result"]
        
        branch_dataframes[branch].append(row_data)
    
    # Convert to DataFrames
    branch_dfs = {}
    for branch, data in branch_dataframes.items():
        branch_dfs[branch] = pd.DataFrame(data)
    
    # Subject analysis
    subject_analysis = {}
    for s in students:
        for subject, grade in s["_subjects_dict"].items():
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

    # Faculty analysis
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

    df_faculty = pd.DataFrame(faculty_analysis)

    # Branch summary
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

    # Write to Excel in memory
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # Branch summary
        df_branch_summary.to_excel(writer, sheet_name="Branch_Summary", index=False)
        
        # Register-style sheets for each branch
        for branch, df in branch_dfs.items():
            safe_name = branch.replace(" & ", "_").replace(" ", "_")[:31]
            df.to_excel(writer, sheet_name=f"{safe_name}", index=False)
        
        # Overall subject analysis
        df_subjects.to_excel(writer, sheet_name="Subject_Analysis", index=False)
        
        # Faculty analysis
        df_faculty.to_excel(writer, sheet_name="Faculty_Analysis", index=False)

    output.seek(0)
    
    # Save temporarily for formatting
    temp_path = "temp_output.xlsx"
    with open(temp_path, 'wb') as f:
        f.write(output.read())
    
    apply_excel_formatting(temp_path)
    
    # Read back formatted file
    with open(temp_path, 'rb') as f:
        formatted_output = io.BytesIO(f.read())
    
    os.remove(temp_path)
    formatted_output.seek(0)
    
    return formatted_output

# HTML Template (updated)
HTML_TEMPLATE = '''
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>KTU Result Analyzer</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            padding: 20px;
        }

        .container { max-width: 900px; margin: 0 auto; }

        .header {
            background: white;
            padding: 30px;
            border-radius: 15px;
            box-shadow: 0 10px 40px rgba(0,0,0,0.1);
            margin-bottom: 30px;
            text-align: center;
        }

        .header h1 {
            color: #667eea;
            font-size: 2.5em;
            margin-bottom: 10px;
        }

        .header p { color: #666; font-size: 1.1em; }

        .card {
            background: white;
            padding: 40px;
            border-radius: 15px;
            box-shadow: 0 10px 40px rgba(0,0,0,0.1);
            margin-bottom: 20px;
        }

        .form-group { margin-bottom: 25px; }

        label {
            display: block;
            margin-bottom: 8px;
            color: #333;
            font-weight: 600;
            font-size: 0.95em;
        }

        input[type="text"],
        input[type="file"],
        textarea {
            width: 100%;
            padding: 12px;
            border: 2px solid #e0e0e0;
            border-radius: 8px;
            font-size: 1em;
            transition: border-color 0.3s;
        }

        input[type="text"]:focus,
        input[type="file"]:focus,
        textarea:focus {
            outline: none;
            border-color: #667eea;
        }

        textarea {
            resize: vertical;
            min-height: 100px;
            font-family: 'Courier New', monospace;
            font-size: 0.9em;
        }

        .file-input-wrapper {
            position: relative;
            border: 3px dashed #667eea;
            border-radius: 8px;
            padding: 30px;
            text-align: center;
            cursor: pointer;
            transition: background-color 0.3s;
        }

        .file-input-wrapper:hover { background-color: #f8f9ff; }

        .file-input-wrapper input[type="file"] {
            position: absolute;
            width: 100%;
            height: 100%;
            top: 0;
            left: 0;
            opacity: 0;
            cursor: pointer;
        }

        .file-icon {
            font-size: 2.5em;
            color: #667eea;
            margin-bottom: 10px;
        }

        .file-text { color: #666; font-size: 1em; }

        .btn {
            width: 100%;
            padding: 15px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            border: none;
            border-radius: 8px;
            font-size: 1.1em;
            font-weight: 600;
            cursor: pointer;
            transition: transform 0.2s;
        }

        .btn:hover { transform: translateY(-2px); }
        .btn:disabled {
            opacity: 0.5;
            cursor: not-allowed;
            transform: none;
        }

        .info-box {
            background: #e3f2fd;
            border-left: 4px solid #2196f3;
            padding: 12px;
            border-radius: 5px;
            margin-top: 10px;
        }

        .info-box p {
            color: #1565c0;
            margin: 3px 0;
            font-size: 0.85em;
        }

        .success-message {
            background: #4caf50;
            color: white;
            padding: 20px;
            border-radius: 8px;
            text-align: center;
            margin-top: 20px;
            display: none;
        }

        .error-message {
            background: #f44336;
            color: white;
            padding: 20px;
            border-radius: 8px;
            text-align: center;
            margin-top: 20px;
            display: none;
        }

        .spinner {
            border: 4px solid #f3f3f3;
            border-top: 4px solid #667eea;
            border-radius: 50%;
            width: 40px;
            height: 40px;
            animation: spin 1s linear infinite;
            margin: 20px auto;
            display: none;
        }

        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }

        .csv-example {
            background: #f5f5f5;
            padding: 15px;
            border-radius: 5px;
            font-family: 'Courier New', monospace;
            font-size: 0.85em;
            margin-top: 10px;
            border: 1px solid #ddd;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📊 KTU Result Analyzer</h1>
            <p>Register-Style Excel Reports with Student Details</p>
        </div>

        <div class="card">
            <form id="uploadForm" enctype="multipart/form-data">
                <div class="form-group">
                    <label>📄 Upload KTU Result PDF</label>
                    <div class="file-input-wrapper">
                        <div class="file-icon">📁</div>
                        <div class="file-text" id="pdfFileText">Click to select PDF file</div>
                        <input type="file" name="pdf_file" id="pdfFile" accept=".pdf" required>
                    </div>
                </div>

                <div class="form-group">
                    <label>📅 Admission Year (e.g., 22 for 2022)</label>
                    <input type="text" name="admission_year" id="admissionYear" value="22" required 
                           placeholder="Enter 22 for EKC22XX, LEKC22XX students">
                </div>

                <div class="form-group">
                    <label>👤 Student Details CSV (Optional but Recommended)</label>
                    <div class="file-input-wrapper">
                        <div class="file-icon">📋</div>
                        <div class="file-text" id="csvFileText">Click to upload student details CSV</div>
                        <input type="file" name="student_csv" id="studentCsv" accept=".csv">
                    </div>
                    <div class="info-box">
                        <p><strong>CSV Format (4 columns):</strong></p>
                        <div class="csv-example">Register Number,Name,Admission Category,Day Scholar/Hostler<br>EKC22CS001,John Doe,Merit,Day Scholar<br>LEKC22CS030,Jane Smith,Management,Hostler</div>
                    </div>
                </div>

                <div class="form-group">
                    <label>👨‍🏫 Faculty Mapping (Optional)</label>
                    <textarea name="faculty_mapping" id="facultyMapping" 
                              placeholder="CST302=Dr. John Smith&#10;CST304=Prof. Sarah Johnson"></textarea>
                </div>

                <button type="submit" class="btn" id="submitBtn">
                    Generate Register-Style Excel
                </button>
            </form>

            <div class="spinner" id="spinner"></div>
            <div class="success-message" id="successMessage">
                ✅ Analysis complete! Your file is downloading...
            </div>
            <div class="error-message" id="errorMessage"></div>
        </div>

        <div class="card">
            <h3 style="margin-bottom: 15px; color: #333;">📋 Excel Output Format:</h3>
            <ul style="color: #666; line-height: 1.8; padding-left: 20px;">
                <li><strong>Register-Style Sheets:</strong> Each branch gets its own sheet with students as rows</li>
                <li><strong>Columns:</strong> Sl No | Reg No | Name | Admission Category | Day Scholar/Hostler | [Each Subject] | Failed Papers | Overall Result</li>
                <li><strong>Color Coding:</strong> Pass grades = Green, Fail grades = Red</li>
                <li><strong>Branch Summary:</strong> Pass/fail statistics</li>
                <li><strong>Subject Analysis:</strong> Overall performance by subject</li>
                <li><strong>Faculty Statistics:</strong> Performance by faculty member</li>
            </ul>
        </div>
    </div>

    <script>
        const form = document.getElementById('uploadForm');
        const pdfInput = document.getElementById('pdfFile');
        const csvInput = document.getElementById('studentCsv');
        const pdfFileText = document.getElementById('pdfFileText');
        const csvFileText = document.getElementById('csvFileText');
        const spinner = document.getElementById('spinner');
        const successMessage = document.getElementById('successMessage');
        const errorMessage = document.getElementById('errorMessage');
        const submitBtn = document.getElementById('submitBtn');

        pdfInput.addEventListener('change', function(e) {
            if (e.target.files.length > 0) {
                pdfFileText.textContent = e.target.files[0].name;
            }
        });

        csvInput.addEventListener('change', function(e) {
            if (e.target.files.length > 0) {
                csvFileText.textContent = e.target.files[0].name;
            }
        });

        form.addEventListener('submit', async function(e) {
            e.preventDefault();
            
            submitBtn.disabled = true;
            spinner.style.display = 'block';
            successMessage.style.display = 'none';
            errorMessage.style.display = 'none';

            const formData = new FormData();
            formData.append('pdf_file', pdfInput.files[0]);
            formData.append('admission_year', document.getElementById('admissionYear').value);
            formData.append('faculty_mapping', document.getElementById('facultyMapping').value);
            
            if (csvInput.files.length > 0) {
                const csvText = await csvInput.files[0].text();
                formData.append('student_csv', csvText);
            }

            try {
                const response = await fetch('/analyze', {
                    method: 'POST',
                    body: formData
                });

                if (response.ok) {
                    const blob = await response.blob();
                    const url = window.URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = 'KTU_Result_Analysis_Register_Style.xlsx';
                    document.body.appendChild(a);
                    a.click();
                    window.URL.revokeObjectURL(url);
                    document.body.removeChild(a);

                    successMessage.style.display = 'block';
                } else {
                    const error = await response.text();
                    errorMessage.textContent = '❌ Error: ' + error;
                    errorMessage.style.display = 'block';
                }
            } catch (error) {
                errorMessage.textContent = '❌ Network error. Please try again.';
                errorMessage.style.display = 'block';
            } finally {
                spinner.style.display = 'none';
                submitBtn.disabled = false;
            }
        });
    </script>
</body>
</html>
'''

@app.route('/')
def index():
    return HTML_TEMPLATE

@app.route('/analyze', methods=['POST'])
def analyze():
    try:
        pdf_file = request.files['pdf_file']
        admission_year = request.form['admission_year']
        faculty_mapping = request.form.get('faculty_mapping', '')
        student_csv = request.form.get('student_csv', '')
        
        if not pdf_file:
            return "No PDF file uploaded", 400
        
        result_file = process_pdf(pdf_file, admission_year, faculty_mapping, student_csv)
        
        return send_file(
            result_file,
            as_attachment=True,
            download_name='KTU_Result_Analysis_Register_Style.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        return str(e), 500

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)