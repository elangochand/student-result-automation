import os
import tkinter as tk
from tkinter import filedialog

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


EXPECTED_HEADERS = ["Name", "Tamil", "English", "Maths"]


def choose_input_file():
    root = tk.Tk()
    root.withdraw()

    file_path = filedialog.askopenfilename(
        title="Select Student Input Excel File",
        filetypes=[
            ("Excel files", "*.xlsx *.xlsm"),
            ("All files", "*.*")
        ]
    )

    root.destroy()
    return file_path


def choose_output_file():
    root = tk.Tk()
    root.withdraw()

    file_path = filedialog.asksaveasfilename(
        title="Save Student Report",
        defaultextension=".xlsx",
        initialfile="student_report.xlsx",
        filetypes=[
            ("Excel files", "*.xlsx")
        ]
    )

    root.destroy()
    return file_path


def validate_headers(ws):
    found_headers = [
        str(cell.value).strip() if cell.value is not None else ""
        for cell in ws[1]
    ]

    while found_headers and found_headers[-1] == "":
        found_headers.pop()

    if found_headers != EXPECTED_HEADERS:
        print("\n--- Header Validation Error ---")
        print("\nExpected Headers:")
        print(" | ".join(EXPECTED_HEADERS))

        print("\nFound Headers:")
        print(" | ".join(found_headers))

        print("\nProcessing stopped.")
        return False

    print("Header validation: PASS")
    return True


def is_valid_integer_mark(value):
    if isinstance(value, bool):
        return False, None

    if isinstance(value, int):
        return True, value

    if isinstance(value, float):
        if value.is_integer():
            return True, int(value)
        return False, None

    if isinstance(value, str):
        text = value.strip()

        if text.isdigit():
            return True, int(text)

        return False, None

    return False, None


def is_valid_name(name):
    if name is None:
        return False

    name = str(name).strip()

    if not name:
        return False

    clean_name = name.replace(" ", "")

    return clean_name.isalpha()


def create_styles():
    header_font = Font(
        name="Calibri", size=11, bold=True, color="FFFFFF"
    )

    header_fill = PatternFill(
        start_color="1F4E79",
        end_color="1F4E79",
        fill_type="solid"
    )

    error_header_fill = PatternFill(
        start_color="833C0C",
        end_color="833C0C",
        fill_type="solid"
    )

    summary_header_fill = PatternFill(
        start_color="2F5597",
        end_color="2F5597",
        fill_type="solid"
    )

    center_align = Alignment(
        horizontal="center",
        vertical="center"
    )

    left_align = Alignment(
        horizontal="left",
        vertical="center"
    )

    thin_side = Side(style="thin", color="D9D9D9")

    thin_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side
    )

    pass_fill = PatternFill(
        start_color="E2EFDA",
        end_color="E2EFDA",
        fill_type="solid"
    )

    pass_font = Font(
        name="Calibri", size=11, bold=True, color="375623"
    )

    fail_fill = PatternFill(
        start_color="FCE4D6",
        end_color="FCE4D6",
        fill_type="solid"
    )

    fail_font = Font(
        name="Calibri", size=11, bold=True, color="C65911"
    )

    blank_fill = PatternFill(
        start_color="EDEDED",
        end_color="EDEDED",
        fill_type="solid"
    )

    blank_font = Font(
        name="Calibri", size=11, bold=True, color="595959"
    )

    return locals()


def auto_adjust_columns(sheet):
    for column in sheet.columns:
        max_length = 0

        for cell in column:
            max_length = max(max_length, len(str(cell.value or "")))

        letter = get_column_letter(column[0].column)
        sheet.column_dimensions[letter].width = min(
            max(max_length + 4, 14), 60
        )


def style_report_sheet(ws, styles):
    for cell in ws[1]:
        cell.font = styles["header_font"]
        cell.fill = styles["header_fill"]
        cell.alignment = styles["center_align"]

    for row in ws.iter_rows(min_row=2):
        for index, cell in enumerate(row):
            cell.border = styles["thin_border"]

            if index == 0:
                cell.alignment = styles["left_align"]
            else:
                cell.alignment = styles["center_align"]

            if index == 5:
                cell.number_format = "0.00"

            if index == 7:
                if cell.value == "PASS":
                    cell.fill = styles["pass_fill"]
                    cell.font = styles["pass_font"]
                elif cell.value == "FAIL":
                    cell.fill = styles["fail_fill"]
                    cell.font = styles["fail_font"]


def style_error_sheet(ws, styles):
    for cell in ws[1]:
        cell.font = styles["header_font"]
        cell.fill = styles["error_header_fill"]
        cell.alignment = styles["center_align"]

    for row in ws.iter_rows(min_row=2):
        for index, cell in enumerate(row):
            cell.border = styles["thin_border"]

            if index in (0, 3):
                cell.alignment = styles["center_align"]
            else:
                cell.alignment = styles["left_align"]

            if index == 3:
                if cell.value == "REJECTED":
                    cell.fill = styles["fail_fill"]
                    cell.font = styles["fail_font"]
                elif cell.value == "BLANK":
                    cell.fill = styles["blank_fill"]
                    cell.font = styles["blank_font"]


def style_summary_sheet(ws, styles):
    for cell in ws[1]:
        cell.font = styles["header_font"]
        cell.fill = styles["summary_header_fill"]
        cell.alignment = styles["center_align"]

    for row in ws.iter_rows(min_row=2):
        for index, cell in enumerate(row):
            cell.border = styles["thin_border"]
            cell.alignment = (
                styles["left_align"]
                if index == 0
                else styles["center_align"]
            )


def generate_report(input_file, output_file):
    print("\n========================================")
    print(" Student Result Automation - v6")
    print("========================================")

    try:
        wb_in = openpyxl.load_workbook(
            input_file,
            data_only=True
        )

        ws_in = wb_in.active

        print("\n✓ File loaded successfully")

        if not validate_headers(ws_in):
            return False

        wb_out = openpyxl.Workbook()

        ws_report = wb_out.active
        ws_report.title = "Student Report"

        ws_error = wb_out.create_sheet("Error Report")
        ws_summary = wb_out.create_sheet("Execution Summary")

        ws_report.append([
            "Name", "Tamil", "English", "Maths",
            "Total", "Average", "Grade", "Result"
        ])

        ws_error.append([
            "Excel Row", "Name", "Error Details", "Status"
        ])

        ws_summary.append(["Metric", "Count"])

        total_students = 0
        passed_count = 0
        failed_count = 0
        blank_rows = 0
        invalid_records = 0

        styles = create_styles()

        for row_idx, row in enumerate(
            ws_in.iter_rows(
                min_row=2,
                max_col=4,
                values_only=True
            ),
            start=2
        ):
            if (
                not row
                or all(
                    value is None
                    or str(value).strip() == ""
                    for value in row
                )
            ):
                blank_rows += 1

                message = (
                    "இந்த வரிசை காலியாக இருப்பதால் "
                    "தவிர்க்கப்பட்டது."
                )

                print(f"வரிசை {row_idx}: {message}")

                ws_error.append([
                    row_idx, "—", message, "BLANK"
                ])

                continue

            errors = []

            column_names = [
                "பெயர்", "தமிழ்", "ஆங்கிலம்", "கணிதம்"
            ]

            empty_columns = []

            for i in range(4):
                value = row[i]

                if (
                    value is None
                    or str(value).strip() == ""
                ):
                    empty_columns.append(column_names[i])

            if empty_columns:
                errors.append(
                    f"{', '.join(empty_columns)} "
                    "கலம் காலியாக உள்ளது"
                )

            raw_name = row[0]
            name = (
                str(raw_name).strip()
                if raw_name is not None
                else ""
            )

            if name and not is_valid_name(name):
                errors.append(
                    "பெயரில் எழுத்துக்கள் அல்லாத "
                    "எண்கள்/குறியீடுகள் இருப்பதால்"
                )

            subject_names = ["தமிழ்", "ஆங்கிலம்", "கணிதம்"]

            for i in range(1, 4):
                value = row[i]

                if (
                    value is None
                    or str(value).strip() == ""
                ):
                    continue

                valid_integer, mark = (
                    is_valid_integer_mark(value)
                )

                if not valid_integer:
                    errors.append(
                        f"{subject_names[i - 1]} "
                        "மதிப்பெண் முழு எண்களாக "
                        "இல்லாமல் இருப்பதால்"
                    )
                    continue

                if not (0 <= mark <= 100):
                    errors.append(
                        f"{subject_names[i - 1]} "
                        f"({mark}) மதிப்பெண் "
                        "0 முதல் 100 வரை "
                        "இல்லாமல் இருப்பதால்"
                    )

            if errors:
                invalid_records += 1

                error_message = " மற்றும் ".join(errors)

                display_name = name if name else "—"

                print(
                    f"வரிசை {row_idx}: "
                    f"{error_message} "
                    "இந்த வரிசை தவிர்க்கப்பட்டது."
                )

                ws_error.append([
                    row_idx,
                    display_name,
                    error_message,
                    "REJECTED"
                ])

                continue

            tamil = is_valid_integer_mark(row[1])[1]
            english = is_valid_integer_mark(row[2])[1]
            maths = is_valid_integer_mark(row[3])[1]

            total_students += 1

            total = tamil + english + maths
            average = total / 3

            if (
                tamil >= 35
                and english >= 35
                and maths >= 35
            ):
                result = "PASS"
                passed_count += 1
            else:
                result = "FAIL"
                failed_count += 1

            if average >= 90:
                grade = "A"
            elif average >= 75:
                grade = "B"
            elif average >= 60:
                grade = "C"
            elif average >= 50:
                grade = "D"
            else:
                grade = "E"

            ws_report.append([
                name,
                tamil,
                english,
                maths,
                total,
                round(average, 2),
                grade,
                result
            ])

        total_input_records = (
            total_students
            + invalid_records
            + blank_rows
        )

        summary_rows = [
            ["Total Input Records", total_input_records],
            ["Valid Students", total_students],
            ["Invalid Records", invalid_records],
            ["Blank Rows", blank_rows],
            ["Passed", passed_count],
            ["Failed", failed_count]
        ]

        for item in summary_rows:
            ws_summary.append(item)

        style_report_sheet(ws_report, styles)
        style_error_sheet(ws_error, styles)
        style_summary_sheet(ws_summary, styles)

        for sheet in [ws_report, ws_error, ws_summary]:
            auto_adjust_columns(sheet)
            sheet.freeze_panes = "A2"

        ws_report.auto_filter.ref = ws_report.dimensions
        ws_error.auto_filter.ref = ws_error.dimensions

        wb_out.save(output_file)

        print("\n✓ Processing completed")
        print("✓ Report generated successfully")

        print("\n--- Execution Summary ---")
        print(f"Total Input Records: {total_input_records}")
        print(f"Valid Students: {total_students}")
        print(f"Invalid Records: {invalid_records}")
        print(f"Blank Rows: {blank_rows}")
        print(f"Passed: {passed_count}")
        print(f"Failed: {failed_count}")

        print("\nReport saved as:")
        print(output_file)

        return True

    except FileNotFoundError:
        print("\nError: Input Excel file not found.")
        return False

    except PermissionError:
        print(
            "\nError: Output file cannot be saved. "
            "If it is open in Excel, close it and try again."
        )
        return False

    except Exception as e:
        print(f"\nUnexpected Error: {e}")
        return False


def main():
    input_file = choose_input_file()

    if not input_file:
        print("\nNo input file selected. Program stopped.")
        return

    output_file = choose_output_file()

    if not output_file:
        print("\nNo output file selected. Program stopped.")
        return

    generate_report(input_file, output_file)


if __name__ == "__main__":
    main()
