"""Run generated pairwise cases in Chrome and write an Excel execution report."""

import itertools
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select


BASE_DIR = Path(__file__).resolve().parent
CASES_FILE = BASE_DIR / "pairwise_cases.json"
FORM_FILE = BASE_DIR / "pairwise_form.html"
REPORT_FILE = BASE_DIR / "Practical7_Pairwise_Results.xlsx"
PARAMETERS = {
    "Browser": ["Chrome", "Firefox"],
    "Operating System": ["Windows", "Linux"],
    "User Type": ["Admin", "Guest"],
    "Login Status": ["Valid", "Invalid"],
}
FORM_CONTROLS = {
    "Browser": "browser",
    "Operating System": "operating-system",
    "User Type": "user-type",
    "Login Status": "login-status",
}
RESULT_HEADERS = [
    "TC ID",
    "Test Scenario",
    "Browser",
    "Operating System",
    "User Type",
    "Login Status",
    "Expected Result",
    "Actual Result",
    "Status",
]


def expected_result(test_case):
    return " | ".join(
        f"{name}: {test_case[name]}"
        for name in PARAMETERS
    )


def find_missing_pairs(test_cases):
    """Return required input-value pairs that are absent from test_cases."""
    missing = []
    parameter_names = list(PARAMETERS)

    for first, second in itertools.combinations(parameter_names, 2):
        required = set(itertools.product(PARAMETERS[first], PARAMETERS[second]))
        covered = {
            (case[first], case[second])
            for case in test_cases
        }
        for first_value, second_value in sorted(required - covered):
            missing.append(
                f"{first}={first_value}, {second}={second_value}"
            )

    return missing


def style_table_header(sheet, row, start_column, end_column):
    for column in range(start_column, end_column + 1):
        cell = sheet.cell(row=row, column=column)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def add_test_case_sheet(workbook, test_cases, results):
    sheet = workbook.active
    sheet.title = "Test Case Results"
    sheet.merge_cells("A1:I1")
    sheet["A1"] = "SOFTWARE TESTING - PRACTICAL 7: PAIRWISE TESTING"
    sheet["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    sheet["A1"].alignment = Alignment(horizontal="center")

    metadata = [
        ("Subject", "Software Testing"),
        ("Subject Code", "05BC3601"),
        ("Practical", "Pairwise Testing - Form Combinations"),
        ("Aim", "Generate, execute, and verify all-pairs test cases."),
    ]
    for row_number, (label, value) in enumerate(metadata, start=2):
        sheet.cell(row=row_number, column=1, value=label).font = Font(bold=True)
        sheet.cell(row=row_number, column=2, value=value)

    sheet["J1"] = "Execution Summary"
    sheet["J1"].font = Font(bold=True, color="FFFFFF")
    sheet["J1"].fill = PatternFill("solid", fgColor="1F4E78")
    summary = [
        ("Total", len(test_cases)),
        ("Passed", sum(result["Status"] == "PASS" for result in results)),
        ("Failed", sum(result["Status"] == "FAIL" for result in results)),
    ]
    for row_number, (label, value) in enumerate(summary, start=2):
        sheet.cell(row=row_number, column=10, value=label).font = Font(bold=True)
        sheet.cell(row=row_number, column=11, value=value)

    header_row = 7
    for column, header in enumerate(RESULT_HEADERS, start=1):
        sheet.cell(row=header_row, column=column, value=header)
    style_table_header(sheet, header_row, 1, len(RESULT_HEADERS))

    for row_number, result in enumerate(results, start=header_row + 1):
        for column, header in enumerate(RESULT_HEADERS, start=1):
            sheet.cell(row=row_number, column=column, value=result[header])
        status_cell = sheet.cell(row=row_number, column=9)
        status_cell.font = Font(
            bold=True,
            color="008000" if result["Status"] == "PASS" else "FF0000",
        )

    conclusion_row = header_row + len(results) + 2
    sheet.merge_cells(
        start_row=conclusion_row,
        start_column=1,
        end_row=conclusion_row,
        end_column=9,
    )
    sheet.cell(
        row=conclusion_row,
        column=1,
        value=(
            "Conclusion: Actual Result and Status are based on Selenium execution. "
            "See Pairwise Coverage for coverage verification."
        ),
    ).alignment = Alignment(wrap_text=True, vertical="top")

    widths = [12, 38, 16, 22, 16, 18, 58, 58, 12]
    for column, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.column_dimensions["J"].width = 18
    sheet.column_dimensions["K"].width = 12
    sheet.freeze_panes = "A8"
    sheet.auto_filter.ref = f"A7:I{header_row + len(results)}"
    for row in sheet.iter_rows(min_row=header_row + 1, max_row=header_row + len(results)):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def add_coverage_sheet(workbook, test_cases, missing_pairs):
    sheet = workbook.create_sheet("Pairwise Coverage")
    sheet.merge_cells("A1:B1")
    sheet["A1"] = "PAIRWISE COVERAGE SUMMARY"
    sheet["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    sheet["A1"].alignment = Alignment(horizontal="center")

    total_possible_pairs = sum(
        len(PARAMETERS[first]) * len(PARAMETERS[second])
        for first, second in itertools.combinations(PARAMETERS, 2)
    )
    covered_pairs = total_possible_pairs - len(missing_pairs)
    percentage = (
        covered_pairs / total_possible_pairs * 100
        if total_possible_pairs
        else 100.0
    )
    metrics = [
        ("Total generated test cases", len(test_cases)),
        ("Total possible value pairs", total_possible_pairs),
        ("Number of pairs covered", covered_pairs),
        ("Missing pairs", "None" if not missing_pairs else "\n".join(missing_pairs)),
        ("Pairwise Coverage Percentage", f"{percentage:.2f}%"),
        ("Final Coverage Status", "100% COVERAGE" if not missing_pairs else "INCOMPLETE"),
    ]
    for row_number, (label, value) in enumerate(metrics, start=3):
        sheet.cell(row=row_number, column=1, value=label).font = Font(bold=True)
        sheet.cell(row=row_number, column=2, value=value)
        sheet.cell(row=row_number, column=2).alignment = Alignment(
            vertical="top",
            wrap_text=True,
        )
    sheet.column_dimensions["A"].width = 34
    sheet.column_dimensions["B"].width = 70


def execute_cases(test_cases):
    results = []
    driver = None

    try:
        driver = webdriver.Chrome()
        driver.get(FORM_FILE.as_uri())
        for index, test_case in enumerate(test_cases, start=1):
            expected = expected_result(test_case)
            actual = ""
            try:
                for parameter, control_id in FORM_CONTROLS.items():
                    Select(driver.find_element(By.ID, control_id)).select_by_visible_text(
                        test_case[parameter]
                    )

                driver.find_element(By.ID, "submit-button").click()
                actual = driver.find_element(By.ID, "result").text
                status = "PASS" if actual == expected else "FAIL"
            except WebDriverException as error:
                actual = f"Execution error: {error.msg}"
                status = "FAIL"

            results.append({
                "TC ID": f"TC{index:02d}",
                "Test Scenario": f"Submit generated pairwise combination TC{index:02d}",
                **test_case,
                "Expected Result": expected,
                "Actual Result": actual,
                "Status": status,
            })
    except WebDriverException as error:
        message = f"Chrome startup/navigation error: {error.msg}"
        for index, test_case in enumerate(test_cases, start=1):
            results.append({
                "TC ID": f"TC{index:02d}",
                "Test Scenario": f"Submit generated pairwise combination TC{index:02d}",
                **test_case,
                "Expected Result": expected_result(test_case),
                "Actual Result": message,
                "Status": "FAIL",
            })
    finally:
        if driver is not None:
            driver.quit()

    return results


def main():
    if not CASES_FILE.exists():
        raise SystemExit(
            "Test cases are missing. Run 'python generate_pairwise.py' first."
        )
    if not FORM_FILE.exists():
        raise SystemExit(f"Form file not found: {FORM_FILE}")

    test_cases = json.loads(CASES_FILE.read_text(encoding="utf-8"))
    missing_pairs = find_missing_pairs(test_cases)
    if missing_pairs:
        print("ERROR: Pairwise coverage is incomplete; execution will continue and report it.")
        for pair in missing_pairs:
            print(f"  Missing: {pair}")

    results = execute_cases(test_cases)
    workbook = Workbook()
    add_test_case_sheet(workbook, test_cases, results)
    add_coverage_sheet(workbook, test_cases, missing_pairs)
    workbook.save(REPORT_FILE)

    passed = sum(result["Status"] == "PASS" for result in results)
    failed = len(results) - passed
    print(f"Generated test cases executed: {len(results)}")
    print(f"Passed: {passed}; Failed: {failed}")
    print(f"Pairwise coverage: {100 - len(missing_pairs) / sum(len(PARAMETERS[a]) * len(PARAMETERS[b]) for a, b in itertools.combinations(PARAMETERS, 2)) * 100:.2f}%")
    print(f"Excel report saved to: {REPORT_FILE}")

    if failed or missing_pairs:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
