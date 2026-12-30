"""Run browser compatibility checks and write an Excel execution report."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


PROJECT_DIR = Path(__file__).resolve().parent
PAGE_PATH = PROJECT_DIR / "compatibility_test.html"
REPORT_PATH = PROJECT_DIR / "Practical10_Compatibility_Results.xlsx"
WAIT_SECONDS = 10
FORM_MESSAGE = "Compatibility works"
EXPECTED_FORM_RESULT = f"Message submitted successfully: {FORM_MESSAGE}"

TEST_CASES = [
    (
        "TC01",
        "Browser launches successfully",
        "Browser session starts successfully.",
    ),
    (
        "TC02",
        "Webpage loads successfully",
        "The local compatibility test webpage opens successfully.",
    ),
    ("TC03", "Page title is correct", "Browser Compatibility Testing"),
    ("TC04", "Main heading is visible", "The main heading is visible."),
    ("TC05", "Navigation menu is visible", "The navigation menu is visible."),
    (
        "TC06",
        "Input field accepts text",
        "The input field is displayed, enabled, and accepts text.",
    ),
    (
        "TC07",
        "Submit button displays the correct result message",
        EXPECTED_FORM_RESULT,
    ),
]

BROWSER_NAMES = ("Google Chrome", "Mozilla Firefox", "Microsoft Edge")
RESULT_HEADERS = (
    "TC ID",
    "Test Scenario",
    "Browser",
    "Expected Result",
    "Actual Result",
    "Status",
)
SUMMARY_HEADERS = (
    "Browser Name",
    "Total Test Cases",
    "Passed",
    "Failed",
    "Blocked",
    "Compatibility Result",
)


def start_browser(browser_name: str) -> webdriver.Remote:
    """Start a real browser session; Selenium Manager resolves its driver."""
    if browser_name == "Google Chrome":
        options = webdriver.ChromeOptions()
        options.add_argument("--headless=new")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        return webdriver.Chrome(options=options)
    if browser_name == "Mozilla Firefox":
        options = webdriver.FirefoxOptions()
        options.add_argument("-headless")
        return webdriver.Firefox(options=options)
    if browser_name == "Microsoft Edge":
        options = webdriver.EdgeOptions()
        options.add_argument("--headless=new")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        return webdriver.Edge(options=options)
    raise ValueError(f"Unsupported browser: {browser_name}")


def run_test_case(driver: webdriver.Remote, tc_id: str) -> str:
    """Perform one case using Selenium and return the observed result."""
    if tc_id == "TC01":
        return "Browser session started successfully."

    if tc_id == "TC02":
        page_url = PAGE_PATH.as_uri()
        driver.get(page_url)
        WebDriverWait(driver, WAIT_SECONDS).until(
            lambda browser: browser.execute_script("return document.readyState")
            == "complete"
        )
        if driver.current_url != page_url:
            raise AssertionError(
                f"Expected local page {page_url}, got {driver.current_url}"
            )
        return f"Local webpage loaded successfully: {driver.current_url}"

    if tc_id == "TC03":
        actual_title = driver.title
        if actual_title != "Browser Compatibility Testing":
            raise AssertionError(
                f"Expected title 'Browser Compatibility Testing', got "
                f"{actual_title!r}"
            )
        return f"Page title is '{actual_title}'."

    if tc_id == "TC04":
        heading = driver.find_element(By.TAG_NAME, "h1")
        if not heading.is_displayed():
            raise AssertionError("The main heading is not visible.")
        if heading.text != "Browser Compatibility Testing":
            raise AssertionError(f"Unexpected main heading: {heading.text!r}")
        return f"Visible main heading: {heading.text}"

    if tc_id == "TC05":
        navigation = driver.find_element(By.TAG_NAME, "nav")
        if not navigation.is_displayed():
            raise AssertionError("The navigation menu is not visible.")
        return f"Navigation menu is visible with {len(navigation.find_elements(By.TAG_NAME, 'a'))} links."

    if tc_id == "TC06":
        message_input = driver.find_element(By.ID, "message-input")
        if not message_input.is_displayed() or not message_input.is_enabled():
            raise AssertionError("The input field is not displayed and enabled.")
        message_input.clear()
        message_input.send_keys("Input accepted")
        actual_value = message_input.get_attribute("value")
        if actual_value != "Input accepted":
            raise AssertionError(f"Input value was {actual_value!r}.")
        return f"Input field accepted text: {actual_value}"

    if tc_id == "TC07":
        message_input = driver.find_element(By.ID, "message-input")
        submit_button = driver.find_element(By.ID, "submit-button")
        if not submit_button.is_displayed() or not submit_button.is_enabled():
            raise AssertionError("The Submit button is not displayed and enabled.")
        message_input.clear()
        message_input.send_keys(FORM_MESSAGE)
        submit_button.click()
        result = WebDriverWait(driver, WAIT_SECONDS).until(
            EC.visibility_of_element_located((By.ID, "result-message"))
        )
        actual_result = result.text
        if actual_result != EXPECTED_FORM_RESULT:
            raise AssertionError(
                f"Expected result {EXPECTED_FORM_RESULT!r}, got {actual_result!r}"
            )
        return actual_result

    raise ValueError(f"Unknown test case: {tc_id}")


def execute_browser(browser_name: str) -> list[dict[str, str]]:
    """Attempt all seven test cases for one browser and retain observed outcomes."""
    records: list[dict[str, str]] = []
    try:
        driver = start_browser(browser_name)
    except Exception as error:
        actual = f"Browser/WebDriver could not start: {error}".strip()
        for tc_id, scenario, expected in TEST_CASES:
            records.append(
                {
                    "TC ID": tc_id,
                    "Test Scenario": scenario,
                    "Browser": browser_name,
                    "Expected Result": expected,
                    "Actual Result": actual,
                    "Status": "BLOCKED",
                }
            )
        print(f"[{browser_name}] BLOCKED - {actual}")
        return records

    try:
        for tc_id, scenario, expected in TEST_CASES:
            try:
                actual = run_test_case(driver, tc_id)
                status = "PASS"
            except Exception as error:
                actual = f"{type(error).__name__}: {error}".strip()
                status = "FAIL"

            records.append(
                {
                    "TC ID": tc_id,
                    "Test Scenario": scenario,
                    "Browser": browser_name,
                    "Expected Result": expected,
                    "Actual Result": actual,
                    "Status": status,
                }
            )
            print(f"[{browser_name}] {tc_id} {status} - {actual}")
    finally:
        try:
            driver.quit()
        except Exception as error:
            print(f"[{browser_name}] Browser cleanup warning: {error}")

    return records


def style_table_header(sheet, row_number: int, column_count: int) -> None:
    """Apply the shared report header style."""
    fill = PatternFill("solid", fgColor="1F4E78")
    for column in range(1, column_count + 1):
        cell = sheet.cell(row=row_number, column=column)
        cell.fill = fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_report(records: list[dict[str, str]]) -> None:
    """Create the two-sheet workbook from the Selenium execution records."""
    workbook = Workbook()
    results_sheet = workbook.active
    results_sheet.title = "Test Results"
    summary_sheet = workbook.create_sheet("Browser Summary")

    title_fill = PatternFill("solid", fgColor="1F4E78")
    table_fill = PatternFill("solid", fgColor="4472C4")
    results_sheet.merge_cells("A1:F1")
    results_sheet["A1"] = "SOFTWARE TESTING - PRACTICAL 10"
    results_sheet["A1"].font = Font(bold=True, color="FFFFFF", size=14)
    results_sheet["A1"].fill = title_fill
    results_sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    results_sheet.merge_cells("I1:J1")
    results_sheet["I1"] = "Execution Summary"
    results_sheet["I1"].font = Font(bold=True, color="FFFFFF")
    results_sheet["I1"].fill = title_fill
    results_sheet["I1"].alignment = Alignment(horizontal="center")

    for row_number, label, value in (
        (2, "Subject", "Software Testing"),
        (3, "Subject Code", "05BC3601"),
        (4, "Practical", "Compatibility Testing"),
        (
            5,
            "Aim",
            "To execute webpage compatibility test cases in Chrome, Firefox, and Edge.",
        ),
    ):
        label_cell = results_sheet.cell(row_number + 1, 1, label)
        label_cell.font = Font(bold=True)
        results_sheet.merge_cells(
            start_row=row_number + 1,
            start_column=2,
            end_row=row_number + 1,
            end_column=6,
        )
        results_sheet.cell(row_number + 1, 2, value)

    passed_total = sum(record["Status"] == "PASS" for record in records)
    failed_total = sum(record["Status"] == "FAIL" for record in records)
    blocked_total = sum(record["Status"] == "BLOCKED" for record in records)
    for row_number, label, value in (
        (2, "Total", len(records)),
        (3, "Passed", passed_total),
        (4, "Failed", failed_total),
        (5, "Blocked", blocked_total),
    ):
        results_sheet.cell(row_number, 9, label).font = Font(bold=True)
        results_sheet.cell(row_number, 9).alignment = Alignment(horizontal="center")
        results_sheet.cell(row_number, 10, value).alignment = Alignment(horizontal="center")

    header_row = 8
    for column, header in enumerate(RESULT_HEADERS, start=1):
        cell = results_sheet.cell(header_row, column, header)
        cell.fill = table_fill
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_number, record in enumerate(records, start=header_row + 1):
        for column, header in enumerate(RESULT_HEADERS, start=1):
            cell = results_sheet.cell(row_number, column, record[header])
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if header == "Status":
                color = {
                    "PASS": "E2F0D9",
                    "FAIL": "FCE4D6",
                    "BLOCKED": "FFF2CC",
                }[record["Status"]]
                cell.fill = PatternFill("solid", fgColor=color)
                cell.font = Font(bold=True)

    results_sheet.freeze_panes = f"A{header_row + 1}"
    results_sheet.auto_filter.ref = f"A{header_row}:F{header_row + len(records)}"
    results_sheet.row_dimensions[1].height = 28
    results_sheet.row_dimensions[header_row].height = 34
    result_widths = {
        "A": 12,
        "B": 42,
        "C": 20,
        "D": 48,
        "E": 64,
        "F": 13,
        "G": 3,
        "H": 3,
        "I": 20,
        "J": 12,
    }
    for column, width in result_widths.items():
        results_sheet.column_dimensions[column].width = width
    for row_number in range(header_row + 1, header_row + len(records) + 1):
        results_sheet.row_dimensions[row_number].height = 38

    conclusion_row = header_row + len(records) + 3
    results_sheet.cell(conclusion_row, 1, "Conclusion").font = Font(bold=True)
    results_sheet.merge_cells(
        start_row=conclusion_row,
        start_column=2,
        end_row=conclusion_row + 1,
        end_column=6,
    )
    results_sheet.cell(
        conclusion_row,
        2,
        "Compatibility test cases were executed in Chrome, Firefox, and Edge. "
        "Actual results and statuses are recorded for every browser execution.",
    ).alignment = Alignment(vertical="top", wrap_text=True)

    summary_sheet.merge_cells("A1:F1")
    summary_sheet["A1"] = "BROWSER COMPATIBILITY SUMMARY"
    summary_sheet["A1"].font = Font(size=14, bold=True, color="FFFFFF")
    summary_sheet["A1"].fill = title_fill
    summary_sheet["A1"].alignment = Alignment(horizontal="center")
    summary_header_row = 3
    for column, header in enumerate(SUMMARY_HEADERS, start=1):
        cell = summary_sheet.cell(summary_header_row, column, header)
        cell.fill = table_fill
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_number, browser_name in enumerate(BROWSER_NAMES, start=summary_header_row + 1):
        browser_records = [row for row in records if row["Browser"] == browser_name]
        passed = sum(row["Status"] == "PASS" for row in browser_records)
        failed = sum(row["Status"] == "FAIL" for row in browser_records)
        blocked = sum(row["Status"] == "BLOCKED" for row in browser_records)
        if failed:
            compatibility_result = "FAIL"
        elif blocked:
            compatibility_result = "BLOCKED"
        else:
            compatibility_result = "PASS"
        summary_values = (
            browser_name,
            len(browser_records),
            passed,
            failed,
            blocked,
            compatibility_result,
        )
        for column, value in enumerate(summary_values, start=1):
            cell = summary_sheet.cell(row_number, column, value)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if column == 6:
                fill_color = {
                    "PASS": "E2F0D9",
                    "FAIL": "FCE4D6",
                    "BLOCKED": "FFF2CC",
                }[compatibility_result]
                cell.fill = PatternFill("solid", fgColor=fill_color)
                cell.font = Font(bold=True)

    summary_sheet.freeze_panes = f"A{summary_header_row + 1}"
    summary_sheet.auto_filter.ref = f"A{summary_header_row}:F{summary_header_row + len(BROWSER_NAMES)}"
    summary_sheet.row_dimensions[1].height = 28
    summary_sheet.row_dimensions[summary_header_row].height = 34
    summary_widths = (24, 20, 14, 14, 14, 24)
    for index, width in enumerate(summary_widths, start=1):
        summary_sheet.column_dimensions[get_column_letter(index)].width = width

    workbook.save(REPORT_PATH)


def main() -> None:
    if not PAGE_PATH.is_file():
        raise FileNotFoundError(f"Compatibility webpage not found: {PAGE_PATH}")

    execution_records: list[dict[str, str]] = []
    for browser_name in BROWSER_NAMES:
        execution_records.extend(execute_browser(browser_name))

    if len(execution_records) != len(TEST_CASES) * len(BROWSER_NAMES):
        raise RuntimeError(
            f"Expected 21 execution records, got {len(execution_records)}."
        )

    write_report(execution_records)
    print(f"\nExcel report created: {REPORT_PATH}")


if __name__ == "__main__":
    main()
