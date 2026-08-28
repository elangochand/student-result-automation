# Student Result Automation – v6

A Python + Excel automation project for validating student marks,
calculating results, and generating a professional Excel report.

## Features

- Excel file picker – no hard-coded input filename
- Output file picker
- Exact header validation
- Tamil and English Unicode name support
- Name validation
- Marks validation: integer and 0–100
- Blank cell and blank row detection
- Multiple validation errors per row
- Total and Average calculation
- PASS / FAIL calculation
- Grade calculation
- Professional Excel formatting
- Student Report
- Error Report
- Execution Summary
- Exception handling

## Required Excel Headers

The first row must contain exactly:

Name | Tamil | English | Maths

## Installation

Install Python 3.10+.

Then open Command Prompt in this folder and run:

    pip install -r requirements.txt

## Run

    python student_result_v6.py

A file picker opens. Select the input Excel file.

Then choose where to save the generated report.

## Output

The generated workbook contains three sheets:

1. Student Report
2. Error Report
3. Execution Summary

## Portfolio Description

Student Result Automation is a practical Python automation project
that validates Excel student records, identifies invalid data,
calculates totals/averages/grades, and produces a structured
three-sheet Excel report.

## Testing Completed

The project has been tested with:

- Header validation
- Missing/extra/duplicate headers
- Tamil Unicode names
- Invalid names
- Blank cells
- Invalid marks
- Boundary marks 0, 35, 100
- Marks -1 and 101
- Non-integer marks
- Multiple errors in one row
- Blank rows
- 30-record integration test
- 1,000-record stress test
- Real-world edge cases
