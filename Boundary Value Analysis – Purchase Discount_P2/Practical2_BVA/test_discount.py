"""Run Selenium boundary-value tests and write an Excel execution report."""

from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import sys
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


BASE_DIR = Path(__file__).resolve().parent
PAGE_URL = (BASE_DIR / "discount.html").as_uri()
REPORT_PATH = BASE_DIR / "test_results.xlsx"
VALIDATION_ERROR = "Please enter an amount between ₹0 and ₹100,000."
CENT = Decimal("0.01")


@dataclass(frozen=True)
class TestCase:
    tc_id: str
    scenario: str
    amount: int


TEST_CASES = (
    TestCase("TC01", "Minimum valid purchase amount", 0),
    TestCase("TC02", "Just below first discount boundary", 999),
    TestCase("TC03", "At first discount boundary", 1000),
    TestCase("TC04", "Just above first discount boundary", 1001),
    TestCase("TC05", "Just below second discount boundary", 4999),
    TestCase("TC06", "At second discount boundary", 5000),
    TestCase("TC07", "Just above second discount boundary", 5001),
    TestCase("TC08", "Just below third discount boundary", 9999),
    TestCase("TC09", "At third discount boundary", 10000),
    TestCase("TC10", "Just above third discount boundary", 10001),
    TestCase("TC11", "Maximum valid purchase amount", 100000),
    TestCase("TC12", "Just above maximum valid amount", 100001),
    TestCase("TC13", "Invalid negative purchase amount", -1),
)


@dataclass
class TestResult:
    test_case: TestCase
    expected_percentage: str
    expected_discount: str
    expected_final: str
    actual_result: str
    status: str


def expected_values(amount: int) -> tuple[str, str, str]:
    """Calculate expected outputs independently from the page implementation."""
    if amount < 0 or amount > 100000:
        return "N/A", "N/A", VALIDATION_ERROR

    purchase = Decimal(amount)
    if purchase >= Decimal("10000"):
        rate = Decimal("15")
    elif purchase >= Decimal("5000"):
        rate = Decimal("10")
    elif purchase >= Decimal("1000"):
        rate = Decimal("5")
    else:
        rate = Decimal("0")

    discount = (purchase * rate / Decimal("100")).quantize(
        CENT, rounding=ROUND_HALF_UP
    )
    final_amount = (purchase - discount).quantize(CENT, rounding=ROUND_HALF_UP)
    return (
        f"{rate}%",
        format_rupees(discount),
        format_rupees(final_amount),
    )


def format_rupees(amount: Decimal) -> str:
    whole, fraction = f"{amount:,.2f}".split(".")
    return f"₹{whole}.{fraction}"


def prepare_results() -> list[TestResult]:
    return [
        TestResult(case, *expected_values(case.amount), "", "FAIL")
        for case in TEST_CASES
    ]


def read_displayed_result(driver: webdriver.Chrome) -> tuple[str, str, str, str]:
    return (
        driver.find_element(By.ID, "discount-percentage").text.strip(),
        driver.find_element(By.ID, "discount-amount").text.strip(),
        driver.find_element(By.ID, "final-amount").text.strip(),
        driver.find_element(By.ID, "validation-message").text.strip(),
    )


def run_test_cases(driver: webdriver.Chrome, results: list[TestResult]) -> None:
    wait = WebDriverWait(driver, 10)
    driver.get(PAGE_URL)
    wait.until(EC.visibility_of_element_located((By.ID, "purchase-amount")))

    for result in results:
        case = result.test_case
        try:
            amount_input = driver.find_element(By.ID, "purchase-amount")
            amount_input.clear()
            amount_input.send_keys(str(case.amount))
            driver.find_element(By.ID, "calculate-button").click()
            wait.until(
                lambda browser: browser.find_element(
                    By.ID, "result"
                ).get_attribute("data-state")
                in ("valid", "invalid")
            )

            percentage, discount, final_amount, message = read_displayed_result(driver)
            expected = (
                result.expected_percentage,
                result.expected_discount,
                result.expected_final,
            )
            if result.expected_final == VALIDATION_ERROR:
                actual = f"Validation Error: {message}"
                passed = (
                    message == VALIDATION_ERROR
                    and percentage == "—"
                    and discount == "—"
                    and final_amount == "—"
                )
            else:
                actual = (
                    f"Discount: {percentage}; Discount Amount: {discount}; "
                    f"Final Amount: {final_amount}"
                )
                passed = (percentage, discount, final_amount) == expected and not message

            result.actual_result = actual
            result.status = "PASS" if passed else "FAIL"
        except (TimeoutException, WebDriverException) as exc:
            result.actual_result = f"Execution error: {type(exc).__name__}: {exc}"
            result.status = "FAIL"
            print(f"{case.tc_id} failed to execute: {exc}", file=sys.stderr)

        print(f"{case.tc_id} | Amount {case.amount:,} | {result.status}")


def write_report(results: list[TestResult], path: Path = REPORT_PATH) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Practical 2 - BVA"
    headers = [
        "TC_ID",
        "Test Scenario",
        "Purchase Amount",
        "Expected Discount Percentage",
        "Expected Discount Amount",
        "Expected Final Amount",
        "Actual Result",
        "Status",
    ]
    navy_fill = PatternFill("solid", fgColor="17365D")
    light_blue_fill = PatternFill("solid", fgColor="D9EAF7")
    white_bold = Font(color="FFFFFF", bold=True)
    title_font = Font(name="Arial", size=15, bold=True, color="FFFFFF")
    label_font = Font(bold=True, color="17365D")
    thin_gray = Side(style="thin", color="CBD5E1")
    cell_border = Border(
        left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray
    )

    sheet["A1"] = "SOFTWARE TESTING - PRACTICAL 2"
    sheet["A1"].fill = navy_fill
    sheet["A1"].font = title_font
    sheet["A1"].alignment = Alignment(vertical="center")
    sheet.merge_cells("A1:H1")
    metadata = [
        ("Subject", "Software Testing"),
        ("Subject Code", "05BC3601"),
        ("Practical", "Boundary Value Analysis - Purchase Discount"),
        (
            "Aim",
            "To test purchase discount calculations at boundaries using BVA.",
        ),
    ]
    for row_number, (label, value) in enumerate(metadata, start=2):
        sheet.cell(row_number, 1, label)
        sheet.cell(row_number, 2, value)
        sheet.cell(row_number, 1).font = label_font
        sheet.cell(row_number, 1).fill = light_blue_fill
        sheet.cell(row_number, 1).border = cell_border
        sheet.cell(row_number, 2).border = cell_border
        sheet.cell(row_number, 2).alignment = Alignment(wrap_text=True, vertical="top")

    passed = sum(result.status == "PASS" for result in results)
    failed = sum(result.status == "FAIL" for result in results)
    summary = [
        ("Total", len(results)),
        ("Passed", passed),
        ("Failed", failed),
    ]
    sheet["J1"] = "Execution Summary"
    sheet["J1"].fill = navy_fill
    sheet["J1"].font = white_bold
    sheet["J1"].alignment = Alignment(horizontal="center")
    for row_number, (label, value) in enumerate(summary, start=2):
        sheet.cell(row_number, 10, label)
        sheet.cell(row_number, 11, value)
        for cell in sheet[row_number][9:11]:
            cell.border = cell_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        sheet.cell(row_number, 10).font = label_font
        sheet.cell(row_number, 10).fill = light_blue_fill
    sheet["J5"] = "Overall"
    sheet["K5"] = "PASS" if failed == 0 else "FAIL"
    for cell in sheet[5][9:11]:
        cell.border = cell_border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    header_row = 7
    for column, header in enumerate(headers, start=1):
        sheet.cell(header_row, column, header)
    for row_number, result in enumerate(results, start=header_row + 1):
        case = result.test_case
        values = [
            case.tc_id,
            case.scenario,
            case.amount,
            result.expected_percentage,
            result.expected_discount,
            result.expected_final,
            result.actual_result or "Not executed",
            result.status,
        ]
        for column, value in enumerate(values, start=1):
            sheet.cell(row_number, column, value)

    for cell in sheet[header_row]:
        cell.fill = navy_fill
        cell.font = white_bold
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border

    pass_fill = PatternFill("solid", fgColor="C6EFCE")
    pass_font = Font(color="006100", bold=True)
    fail_fill = PatternFill("solid", fgColor="FFC7CE")
    fail_font = Font(color="9C0006", bold=True)
    for row in sheet.iter_rows(
        min_row=header_row + 1, max_row=header_row + len(results)
    ):
        for cell in row:
            cell.border = cell_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        status_cell = row[7]
        if status_cell.value == "PASS":
            status_cell.fill = pass_fill
            status_cell.font = pass_font
        else:
            status_cell.fill = fail_fill
            status_cell.font = fail_font

    overall_cell = sheet["K5"]
    overall_cell.fill = pass_fill if failed == 0 else fail_fill
    overall_cell.font = pass_font if failed == 0 else fail_font

    conclusion_row = header_row + len(results) + 3
    sheet.cell(
        conclusion_row,
        1,
        "Conclusion",
    )
    sheet.cell(
        conclusion_row,
        2,
        (
            f"{len(results)} boundary-value test cases were executed. "
            f"{passed} passed and {failed} failed. Actual results and statuses "
            "were generated automatically by Selenium and verified against "
            "independently calculated expected values."
        ),
    )
    sheet.cell(conclusion_row, 1).font = label_font
    sheet.cell(conclusion_row, 1).fill = light_blue_fill
    sheet.cell(conclusion_row, 1).border = cell_border
    sheet.cell(conclusion_row, 2).border = cell_border
    sheet.cell(conclusion_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    sheet.merge_cells(
        start_row=conclusion_row,
        start_column=2,
        end_row=conclusion_row,
        end_column=8,
    )

    widths = [12, 38, 18, 24, 24, 23, 58, 12, 3, 18, 12]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = "A8"
    sheet.auto_filter.ref = f"A{header_row}:H{header_row + len(results)}"
    sheet.row_dimensions[1].height = 36
    sheet.row_dimensions[header_row].height = 34
    sheet.row_dimensions[conclusion_row].height = 45
    sheet.sheet_view.showGridLines = False
    workbook.save(path)


def main() -> int:
    results = prepare_results()
    driver: Optional[webdriver.Chrome] = None
    execution_error: Optional[WebDriverException] = None

    try:
        driver = webdriver.Chrome()
        run_test_cases(driver, results)
    except WebDriverException as exc:
        execution_error = exc
        for result in results:
            if not result.actual_result:
                result.actual_result = (
                    f"Browser setup error: {type(exc).__name__}: {exc}"
                )
                result.status = "FAIL"
    finally:
        if driver is not None:
            try:
                driver.quit()
            except WebDriverException as exc:
                print(f"Could not close Chrome cleanly: {exc}", file=sys.stderr)

    write_report(results)
    print(f"\nExcel report saved to: {REPORT_PATH}")
    passed = sum(result.status == "PASS" for result in results)
    print(f"Summary: {passed}/{len(results)} passed; {len(results) - passed} failed.")
    if execution_error is not None:
        print(f"Browser execution failed: {execution_error}", file=sys.stderr)
        return 1
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
