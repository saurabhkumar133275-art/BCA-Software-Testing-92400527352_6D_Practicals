"""Run date boundary tests in Chrome and save their actual results to Excel."""

from pathlib import Path
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait


BASE_DIR = Path(__file__).resolve().parent
PAGE_PATH = BASE_DIR / "date_input.html"
REPORT_PATH = BASE_DIR / "Practical3_Date_BVA_Results.xlsx"

TEST_CASES = [
    {
        "id": "TC01",
        "scenario": "Enter the minimum valid date",
        "date": "2020-01-01",
        "display_date": "01-01-2020",
        "expected": "Accepted",
    },
    {
        "id": "TC02",
        "scenario": "Enter the maximum valid date",
        "date": "2030-12-31",
        "display_date": "31-12-2030",
        "expected": "Accepted",
    },
    {
        "id": "TC03",
        "scenario": "Enter one day below the minimum date",
        "date": "2019-12-31",
        "display_date": "31-12-2019",
        "expected": "Rejected",
    },
    {
        "id": "TC04",
        "scenario": "Enter one day above the maximum date",
        "date": "2031-01-01",
        "display_date": "01-01-2031",
        "expected": "Rejected",
    },
]


def run_test_cases():
    """Execute each case in Chrome and determine status from the page response."""
    options = webdriver.ChromeOptions()
    options.add_argument("--headless")
    options.add_argument("--lang=en-US")
    options.add_argument("--window-size=1280,900")

    try:
        driver = webdriver.Chrome(options=options)
    except WebDriverException as error:
        raise RuntimeError(
            "Could not start Chrome. Install Google Chrome and ensure Selenium "
            "can access ChromeDriver, then try again."
        ) from error

    results = []
    try:
        driver.get(PAGE_PATH.as_uri())

        for case in TEST_CASES:
            actual = "Not executed"
            try:
                date_input = driver.find_element(By.ID, "date-input")
                date_input.clear()
                # Chrome's en-US date control expects month, day, then year.
                keyboard_date = datetime.strptime(
                    case["date"], "%Y-%m-%d"
                ).strftime("%m%d%Y")
                date_input.send_keys(keyboard_date)
                driver.find_element(By.CSS_SELECTOR, "button[type='submit']").click()

                message = WebDriverWait(driver, 5).until(
                    lambda browser: (
                        element
                        if (element := browser.find_element(By.ID, "message")).text
                        else False
                    )
                )
                result = message.get_attribute("data-result")
                if result not in ("accepted", "rejected"):
                    raise AssertionError(
                        f"Unexpected page result {result!r}: {message.text}"
                    )
                actual = result.capitalize()
            except (WebDriverException, AssertionError) as error:
                actual = f"Execution error: {error}"

            results.append(
                {
                    "id": case["id"],
                    "scenario": case["scenario"],
                    "date": case["display_date"],
                    "expected": case["expected"],
                    "actual": actual,
                    "status": "PASS" if actual == case["expected"] else "FAIL",
                }
            )
    finally:
        driver.quit()

    return results


def create_report(results):
    """Write the executed test results and summary in a formatted workbook."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Practical 3 - Date BVA"

    sheet.merge_cells("A1:F1")
    sheet["A1"] = "SOFTWARE TESTING - PRACTICAL 3"
    sheet["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="404040")
    sheet["A1"].alignment = Alignment(horizontal="center")

    metadata = [
        ("A3", "Subject", "B3", "Software Testing"),
        ("A4", "Subject Code", "B4", "05BC3601"),
        ("A5", "Practical", "B5", "Boundary Value Analysis - Date Input"),
        (
            "A6",
            "Aim",
            "B6",
            "To test the minimum, maximum, and out-of-range date boundaries.",
        ),
    ]
    for label_cell, label, value_cell, value in metadata:
        sheet[label_cell] = label
        sheet[label_cell].font = Font(bold=True)
        sheet[value_cell] = value
    sheet.merge_cells("B5:F5")
    sheet.merge_cells("B6:F6")

    sheet["H2"] = "Execution Summary"
    sheet["H2"].font = Font(bold=True, color="FFFFFF")
    sheet["H2"].fill = PatternFill("solid", fgColor="404040")
    sheet["H3"] = "Total"
    sheet["I3"] = len(results)
    sheet["H4"] = "Passed"
    sheet["I4"] = sum(row["status"] == "PASS" for row in results)
    sheet["H5"] = "Failed"
    sheet["I5"] = sum(row["status"] == "FAIL" for row in results)

    headers = [
        "TC ID",
        "Test Scenario",
        "Input Date",
        "Expected Result",
        "Actual Result",
        "Status",
    ]
    header_row = 8
    for column, header in enumerate(headers, start=1):
        cell = sheet.cell(row=header_row, column=column, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="666666")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    thin_gray = Side(style="thin", color="B7B7B7")
    for row_number, result in enumerate(results, start=header_row + 1):
        values = [
            result["id"],
            result["scenario"],
            result["date"],
            result["expected"],
            result["actual"],
            result["status"],
        ]
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_number, column=column, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(
                left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray
            )
        status_cell = sheet.cell(row=row_number, column=6)
        status_cell.font = Font(
            bold=True,
            color="008000" if result["status"] == "PASS" else "C00000",
        )

    conclusion_row = header_row + len(results) + 3
    sheet.cell(row=conclusion_row, column=1, value="Conclusion").font = Font(bold=True)
    sheet.merge_cells(
        start_row=conclusion_row,
        start_column=2,
        end_row=conclusion_row,
        end_column=6,
    )
    sheet.cell(
        row=conclusion_row,
        column=2,
        value=(
            "Boundary test cases were executed in Selenium. Actual Result and "
            "Status are based on the response shown by the web page."
        ),
    ).alignment = Alignment(wrap_text=True, vertical="top")

    for column, width in {
        "A": 12,
        "B": 36,
        "C": 16,
        "D": 20,
        "E": 35,
        "F": 12,
        "G": 3,
        "H": 20,
        "I": 12,
    }.items():
        sheet.column_dimensions[column].width = width
    sheet.row_dimensions[header_row].height = 32
    sheet.freeze_panes = "A9"
    sheet.sheet_view.showGridLines = False

    workbook.save(REPORT_PATH)


def main():
    results = run_test_cases()
    create_report(results)

    for result in results:
        print(
            f'{result["id"]}: expected={result["expected"]}, '
            f'actual={result["actual"]}, status={result["status"]}'
        )
    print(f"Excel report saved to: {REPORT_PATH}")

    if any(result["status"] == "FAIL" for result in results):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
