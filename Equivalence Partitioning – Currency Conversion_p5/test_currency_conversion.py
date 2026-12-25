from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait


@dataclass(frozen=True)
class TestCase:
    case_id: str
    scenario: str
    amount: str
    source: str
    target: str
    expected: str


TEST_CASES = (
    TestCase("TC01", "Convert INR to USD (supported currencies)", "8350", "INR", "USD", "100.00 USD"),
    TestCase("TC02", "Convert USD to EUR (supported currencies)", "100", "USD", "EUR", "92.57 EUR"),
    TestCase("TC03", "Convert EUR to INR (supported currencies)", "10", "EUR", "INR", "902.00 INR"),
    TestCase("TC04", "Convert USD to USD (same currency)", "25", "USD", "USD", "25.00 USD"),
    TestCase(
        "TC05",
        "Reject unsupported source currency (invalid class)",
        "100",
        "JPY",
        "INR",
        "Error: Unsupported currency: JPY",
    ),
    TestCase(
        "TC06",
        "Reject zero amount (invalid amount class)",
        "0",
        "INR",
        "USD",
        "Error: Amount must be greater than zero.",
    ),
)

BASE_DIR = Path(__file__).resolve().parent
HTML_FILE = BASE_DIR / "index.html"
REPORT_FILE = BASE_DIR / "test_results.xlsx"


def execute_cases() -> list[dict[str, str]]:
    options = Options()
    options.add_argument("--headless")
    options.add_argument("--window-size=1280,900")
    options.add_argument("--disable-gpu")
    driver = webdriver.Chrome(options=options)
    results: list[dict[str, str]] = []

    try:
        driver.get(HTML_FILE.as_uri())
        for case in TEST_CASES:
            for element_id, value in (
                ("amount", case.amount),
                ("from-currency", case.source),
                ("to-currency", case.target),
            ):
                field = driver.find_element(By.ID, element_id)
                field.clear()
                field.send_keys(value)

            driver.find_element(By.ID, "convert").click()
            result_element = WebDriverWait(driver, 5).until(
                lambda browser: browser.find_element(By.ID, "result")
                if browser.find_element(By.ID, "result").text.strip()
                else False
            )
            actual = result_element.text.strip()
            results.append(
                {
                    "case_id": case.case_id,
                    "scenario": case.scenario,
                    "amount": case.amount,
                    "source": case.source,
                    "target": case.target,
                    "expected": case.expected,
                    "actual": actual,
                    "status": "PASS" if actual == case.expected else "FAIL",
                }
            )
    finally:
        driver.quit()

    return results


def create_excel_report(results: list[dict[str, str]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Practical 5 - Currency"
    sheet.freeze_panes = "A8"

    thin_gray = Side(style="thin", color="B7B7B7")
    bordered = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
    blue_fill = PatternFill("solid", fgColor="4472C4")
    green_fill = PatternFill("solid", fgColor="D9EAD3")
    red_fill = PatternFill("solid", fgColor="FCE4D6")
    white_bold = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    bold = Font(name="Calibri", size=10, bold=True)

    sheet.merge_cells("A1:H1")
    sheet["A1"] = "SOFTWARE TESTING - PRACTICAL 5"
    sheet["A1"].font = Font(name="Calibri", size=14, bold=True)
    sheet["A1"].alignment = Alignment(horizontal="center")

    sheet.merge_cells("J1:K1")
    sheet["J1"] = "Execution Summary"
    sheet["J1"].font = bold
    sheet["J1"].fill = blue_fill
    sheet["J1"].alignment = Alignment(horizontal="center")
    for cell in sheet[1][9:11]:
        cell.border = bordered

    metadata = (
        ("Subject", "Software Testing"),
        ("Subject Code", "05BC3601"),
        ("Practical", "Equivalence Partitioning - Currency Conversion"),
        ("Aim", "To test currency conversion with equivalent and non-equivalent input classes."),
    )
    for row_number, (label, value) in enumerate(metadata, start=2):
        sheet.cell(row_number, 1, label).font = bold
        sheet.cell(row_number, 2, value)
        if row_number >= 4:
            sheet.merge_cells(start_row=row_number, start_column=2, end_row=row_number, end_column=8)
            sheet.cell(row_number, 2).alignment = Alignment(wrap_text=True, vertical="center")

    passed = sum(result["status"] == "PASS" for result in results)
    failed = sum(result["status"] == "FAIL" for result in results)
    summary = (("Total", len(results)), ("Passed", passed), ("Failed", failed))
    for row_number, (label, value) in enumerate(summary, start=2):
        sheet.cell(row_number, 10, label).font = bold
        sheet.cell(row_number, 10).border = bordered
        sheet.cell(row_number, 11, value).font = bold
        sheet.cell(row_number, 11).border = bordered
        sheet.cell(row_number, 11).alignment = Alignment(horizontal="center")

    headers = (
        "TC ID",
        "Test Scenario",
        "Amount",
        "From Currency",
        "To Currency",
        "Expected Result",
        "Actual Result",
        "Status",
    )
    for column, header in enumerate(headers, start=1):
        cell = sheet.cell(7, column, header)
        cell.font = white_bold
        cell.fill = blue_fill
        cell.border = bordered
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_number, result in enumerate(results, start=8):
        values = (
            result["case_id"],
            result["scenario"],
            result["amount"],
            result["source"],
            result["target"],
            result["expected"],
            result["actual"],
            result["status"],
        )
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row_number, column, value)
            cell.border = bordered
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        status_cell = sheet.cell(row_number, 8)
        status_cell.font = bold
        status_cell.fill = green_fill if result["status"] == "PASS" else red_fill
        status_cell.alignment = Alignment(horizontal="center", vertical="center")

    conclusion_row = 15
    sheet.cell(conclusion_row, 1, "Conclusion").font = bold
    sheet.merge_cells(start_row=conclusion_row, start_column=2, end_row=conclusion_row, end_column=8)
    sheet.cell(
        conclusion_row,
        2,
        f"Executed {len(results)} cases: {passed} passed, {failed} failed. "
        "INR, USD and EUR are supported equivalent currency inputs; unsupported codes "
        "and non-positive amounts are invalid classes. Rates used: 1 USD = 83.50 INR; "
        "1 EUR = 90.20 INR.",
    )
    sheet.cell(conclusion_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    sheet.row_dimensions[conclusion_row].height = 48

    widths = (12, 43, 13, 16, 16, 34, 34, 12, 3, 18, 12)
    for column, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.row_dimensions[7].height = 34
    for row_number in range(8, 8 + len(results)):
        sheet.row_dimensions[row_number].height = 32

    workbook.save(REPORT_FILE)


def main() -> int:
    results = execute_cases()
    create_excel_report(results)
    passed = sum(result["status"] == "PASS" for result in results)
    failed = len(results) - passed

    for result in results:
        print(
            f'{result["case_id"]}: {result["status"]} | '
            f'expected={result["expected"]} | actual={result["actual"]}'
        )
    print(f"Results: {passed} passed, {failed} failed")
    print(f"Excel report: {REPORT_FILE}")
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
