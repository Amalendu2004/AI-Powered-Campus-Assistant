EXCEL SUPPORT - WINDOWS APPLICATION CONTROL FRIENDLY

This version reads .xlsx files using only Python standard-library modules (zipfile and xml.etree). It does not import pandas, numpy, or openpyxl for Excel reading. The training script also uses csv rather than pandas.

1. Stop the old server (Ctrl+C).
2. Extract this folder.
3. Open this folder in VS Code.
4. Activate your existing venv: venv\Scripts\activate.bat
5. Install requirements: python -m pip install -r requirements.txt
6. Start: python app.py
7. Open http://127.0.0.1:5000

Supported Excel: .xlsx. For old .xls workbooks, open in Excel and Save As .xlsx.

Expected columns include Name / Student Name / Faculty Name, Email / Email ID, Phone / Mobile, Address, Admission Date / Date of Admission, Department, Roll Number, and Designation. The first row of each worksheet must contain column headings.

Example questions:
- What is Ram's email address?
- What is Ram's phone number?
- When was Shyam admitted?
- What department does Sk Latib belong to?

The application returns only the requested field for a matching person, not the whole workbook.
