from dataclasses import dataclass
from pathlib import Path
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


PROJECT_DIR = Path(__file__).resolve().parent
LOGIN_PAGE = PROJECT_DIR / "login.html"
REPORT_FILE = PROJECT_DIR / "test_results.xlsx"
WAIT_SECONDS = 10


@dataclass(frozen=True)
class TestCase:
    tc_id: str
    scenario: str
    username: str
    password: str
    expected_result: str
    expected_message: str


TEST_CASES = (
    TestCase("TC01", "Login with valid credentials", "admin", "12345", "Login successful", "Login Successful"),
    TestCase(
        "TC02",
        "Login with invalid username",
        "user1",
        "12345",
        "Login failed / error message",
        "Invalid username or password.",
    ),
    TestCase(
        "TC03",
        "Login with invalid password",
        "admin",
        "99999",
        "Login failed / error message",
        "Invalid username or password.",
    ),
    TestCase(
        "TC04",
        "Submit with both fields empty",
        "",
        "",
        "Required-field validation shown",
        "Username and password are required.",
    ),
    TestCase(
        "TC05",
        "Submit with username empty",
        "",
        "12345",
        "Username required message",
        "Username is required.",
    ),
    TestCase(
        "TC06",
        "Submit with password empty",
        "admin",
        "",
        "Password required message",
        "Password is required.",
    ),
)

HEADERS = (
    "TC_ID",
    "Test Scenario",
    "Username",
    "Password",
    "Expected Result",
    "Actual Result",
    "Status",
)


def create_report() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Practical 1 - Login"
    worksheet.sheet_view.showGridLines = False

    title_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    header_fill = PatternFill(fill_type="solid", fgColor="4472C4")
    white_bold = Font(color="FFFFFF", bold=True)
    thin_gray = Side(style="thin", color="A6A6A6")
    cell_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)

    worksheet.merge_cells("A1:G1")
    worksheet["A1"] = "SOFTWARE TESTING - PRACTICAL 1"
    worksheet["A1"].fill = title_fill
    worksheet["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    worksheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    worksheet.row_dimensions[1].height = 28

    metadata = (
        ("Subject", "Software Testing"),
        ("Subject Code", "05BC3601"),
        ("Practical", "Introduction to Test Cases - Login Form"),
        ("Aim", "To prepare and execute test cases for a simple login form."),
    )
    for row_number, (label, value) in enumerate(metadata, start=3):
        worksheet.cell(row=row_number, column=1, value=label)
        worksheet.cell(row=row_number, column=1).font = Font(bold=True)
        worksheet.merge_cells(start_row=row_number, start_column=2, end_row=row_number, end_column=7)
        worksheet.cell(row=row_number, column=2, value=value)
        worksheet.cell(row=row_number, column=2).alignment = Alignment(vertical="center", wrap_text=True)

    for column, heading in enumerate(HEADERS, start=1):
        cell = worksheet.cell(row=8, column=column, value=heading.replace("_", " "))
        cell.fill = header_fill
        cell.font = white_bold
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
    worksheet.row_dimensions[8].height = 32

    for row_number, test_case in enumerate(TEST_CASES, start=9):
        values = (
            test_case.tc_id,
            test_case.scenario,
            test_case.username if test_case.username else "(blank)",
            test_case.password if test_case.password else "(blank)",
            test_case.expected_result,
            None,
            None,
        )
        for column, value in enumerate(values, start=1):
            cell = worksheet.cell(row=row_number, column=column, value=value)
            cell.border = cell_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        worksheet.row_dimensions[row_number].height = 38

    worksheet["A17"] = "Conclusion"
    worksheet["A17"].font = Font(bold=True)
    worksheet.merge_cells("B17:G18")
    worksheet["B17"] = (
        "Test cases for valid login, invalid credentials and empty-field validation were prepared. "
        "Actual Result and Status are filled automatically after executing each case."
    )
    worksheet["B17"].alignment = Alignment(vertical="top", wrap_text=True)

    worksheet.merge_cells("I1:J1")
    summary_title = worksheet["I1"]
    summary_title.value = "Execution Summary"
    summary_title.fill = title_fill
    summary_title.font = white_bold
    summary_title.alignment = Alignment(horizontal="center")

    for row, label in enumerate(("Total", "Passed", "Failed"), start=2):
        worksheet.cell(row=row, column=9, value=label)
        worksheet.cell(row=row, column=10, value=0)
        for cell in worksheet[row][8:10]:
            cell.border = cell_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        worksheet.cell(row=row, column=9).font = Font(bold=True)

    column_widths = (12, 31, 16, 16, 32, 32, 14)
    for column, width in enumerate(column_widths, start=1):
        worksheet.column_dimensions[chr(64 + column)].width = width
    worksheet.column_dimensions["H"].width = 3
    worksheet.column_dimensions["I"].width = 20
    worksheet.column_dimensions["J"].width = 12
    worksheet.freeze_panes = "A9"
    worksheet.auto_filter.ref = "A8:G14"
    workbook.save(REPORT_FILE)


def save_result(test_case: TestCase, actual_result: str, status: str) -> None:
    workbook = load_workbook(REPORT_FILE)
    worksheet = workbook["Practical 1 - Login"]
    row_number = next(
        row
        for row in range(9, 15)
        if worksheet.cell(row=row, column=1).value == test_case.tc_id
    )
    worksheet.cell(row=row_number, column=6, value=actual_result)

    status_cell = worksheet.cell(row=row_number, column=7, value=status)
    status_cell.font = Font(bold=True, color="008000" if status == "PASS" else "C00000")
    status_cell.fill = PatternFill(
        fill_type="solid",
        fgColor="E2F0D9" if status == "PASS" else "FCE4D6",
    )

    results = [
        worksheet.cell(row=row, column=7).value
        for row in range(9, 15)
        if worksheet.cell(row=row, column=7).value in ("PASS", "FAIL")
    ]
    worksheet["J2"] = len(TEST_CASES)
    worksheet["J3"] = results.count("PASS")
    worksheet["J4"] = results.count("FAIL")
    workbook.save(REPORT_FILE)


def execute_test_case(
    driver: webdriver.Chrome,
    wait: WebDriverWait,
    test_case: TestCase,
) -> tuple[str, str]:
    driver.get(LOGIN_PAGE.as_uri())
    username_field = wait.until(EC.visibility_of_element_located((By.ID, "username")))
    password_field = wait.until(EC.visibility_of_element_located((By.ID, "password")))

    if test_case.username:
        username_field.send_keys(test_case.username)
    if test_case.password:
        password_field.send_keys(test_case.password)

    driver.find_element(By.ID, "login-button").click()
    message = wait.until(
        lambda browser: (
            element
            if (element := browser.find_element(By.ID, "message")).text.strip()
            else False
        )
    )
    actual_result = message.text.strip()
    status = "PASS" if actual_result == test_case.expected_message else "FAIL"
    return actual_result, status


def main() -> int:
    if not LOGIN_PAGE.is_file():
        raise FileNotFoundError(f"Login page not found: {LOGIN_PAGE}")

    create_report()
    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    driver = webdriver.Chrome(options=options)
    wait = WebDriverWait(driver, WAIT_SECONDS)

    try:
        for test_case in TEST_CASES:
            try:
                actual_result, status = execute_test_case(driver, wait, test_case)
            except (TimeoutException, WebDriverException) as error:
                actual_result = f"ERROR: {type(error).__name__}: {str(error).splitlines()[0]}"
                status = "FAIL"

            save_result(test_case, actual_result, status)
            print(f"{test_case.tc_id} - {status}: {actual_result}")
    finally:
        driver.quit()

    workbook = load_workbook(REPORT_FILE, read_only=True, data_only=True)
    worksheet = workbook["Practical 1 - Login"]
    total, passed, failed = (worksheet.cell(row=row, column=10).value for row in range(2, 5))
    workbook.close()
    print(f"\nSummary: Total={total}, Passed={passed}, Failed={failed}")
    print(f"Excel report: {REPORT_FILE}")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
