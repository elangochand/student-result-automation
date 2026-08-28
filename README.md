Student Result Automation – Python & Excel

A practical Python automation project for validating student marks, calculating results, and generating a professional Excel report.

Features

Input Excel file picker

Output file picker

Exact header validation

English and Tamil Unicode student names

Name validation

Marks validation: integer and 0–100

Blank cell and blank row detection

Multiple errors per record

Total, Average and Grade calculation

PASS / FAIL calculation

Student Report

Error Report

Execution Summary

Professional Excel formatting

Exception handling

Input Format

The first row must contain exactly:

Name | Tamil | English | Maths

Example:

Name

Tamil

English

Maths

Arun

80

85

90

Priya

95

90

92

குமார்

75

80

85

Output

The generated workbook contains:

Student Report

Name, Tamil, English, Maths, Total, Average, Grade and Result.

Error Report

Excel Row, Name, Error Details and Status.

Execution Summary

Total Input Records, Valid Students, Invalid Records, Blank Rows, Passed and Failed.

Validation

The program detects:

Blank Name / Tamil / English / Maths

Marks below 0

Marks above 100

Decimal or non-integer marks

Text marks

Numbers or symbols in names

Multiple errors in one row

Completely blank rows

Incorrect, missing, extra or duplicate headers

Result Rules

A student passes when all three subjects are at least 35.

Average

Grade

90 and above

A

75–89.99

B

60–74.99

C

50–59.99

D

Below 50

E

Technologies

Python

OpenPyXL

Tkinter

Microsoft Excel (.xlsx)

Installation

Install Python 3.10 or later.

pip install -r requirements.txt

Run

python student_result_v6.py

The application opens a file picker, validates the selected Excel file, processes the records, and generates the report.

Testing

The project has been tested with:

Header validation

Tamil Unicode names

Invalid names

Blank cells and rows

Boundary marks 0, 34, 35 and 100

Marks -1 and 101

Decimal/text marks

Multiple errors

30-record integration test

1,000-record stress test

Real-world edge cases

Stress Test Result

Total Input Records: 1000
Valid Students: 850
Invalid Records: 100
Blank Rows: 50
Passed: 241
Failed: 609

Project Structure

student-result-automation/
├── student_result_v6.py
├── sample_students.xlsx
├── sample_student_report.xlsx
├── README.md
└── requirements.txt

Portfolio Skills Demonstrated

Python programming

Excel automation

Data validation

Error handling

File processing

Report generation

Unicode data handling

Testing and debugging

Client-oriented automation

Future Improvements

GUI dashboard

Subject-wise statistics

Class rank calculation

PDF report generation

Charts and dashboards

Automatic email delivery

Standalone .exe application

Author

Elango C

Python & Excel Automation Project
