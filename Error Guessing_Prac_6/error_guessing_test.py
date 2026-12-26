from pathlib import Path
from time import perf_counter

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.common.by import By


BASE_DIR = Path(__file__).resolve().parent
LOGIN_PAGE = BASE_DIR / "login.html"
REPORT_FILE = BASE_DIR / "test_results.xlsx"

TEST_CASES = [
    {
        "id": "TC01",
        "scenario": "Login with a very long username (256 characters)",
        "username": "u" * 256,
        "password": "12345",
        "expected": "Clear maximum-length validation; login is not successful",
        "message": "Username must be no more than 32 characters.",
    },
    {
        "id": "TC02",
        "scenario": "Login with SQL-injection-like characters in password",
        "username": "admin",
        "password": "' OR 'x'='y",
        "expected": "Login rejected with a generic invalid-credentials message",
        "message": "Invalid username or password.",
    },
    {
        "id": "TC03",
        "scenario": "Control: login with valid credentials",
        "username": "admin",
        "password": "12345",
        "expected": "Successful login message",
        "message": "Login successful.",
    },
]


def create_report_template():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Practical 6 - Error Guessing"
    sheet.merge_cells("B1:F1")
    sheet["B1"] = "SOFTWARE TESTING - PRACTICAL 6"
    sheet["J1"] = "Execution Summary"
    sheet["J2"] = "Total"
    sheet["K2"] = len(TEST_CASES)
    sheet["J3"] = "Passed"
    sheet["K3"] = 0
    sheet["J4"] = "Failed"
    sheet["K4"] = 0
    sheet["B2"] = "Subject"
    sheet["C2"] = "Software Testing"
    sheet["B3"] = "Subject Code"
    sheet["C3"] = "05BC3601"
    sheet["B4"] = "Practical"
    sheet["C4"] = "Error Guessing - Login System"
    sheet["B5"] = "Aim"
    sheet["C5"] = (
        "Identify defects caused by unusually long usernames and "
        "SQL-injection-like password input."
    )
    headers = [
        "TC ID",
        "Test Scenario",
        "Username",
        "Password",
        "Expected Result",
        "Actual Result",
        "Status",
    ]
    for column, value in enumerate(headers, start=2):
        sheet.cell(row=7, column=column, value=value)

    for row, test_case in enumerate(TEST_CASES, start=8):
        values = [
            test_case["id"],
            test_case["scenario"],
            f'{len(test_case["username"])} characters' if row == 8 else test_case["username"],
            test_case["password"],
            test_case["expected"],
            "Not executed",
            "NOT RUN",
        ]
        for column, value in enumerate(values, start=2):
            sheet.cell(row=row, column=column, value=value)

    sheet["B13"] = "Conclusion"
    sheet["C13"] = (
        "Run error-guessing cases using Selenium. The page is a local HTML demo; "
        "it does not connect to a server or database."
    )
    workbook.save(REPORT_FILE)


def execute_cases():
    if not LOGIN_PAGE.is_file():
        raise FileNotFoundError(f"Login page not found: {LOGIN_PAGE}")

    workbook = load_workbook(REPORT_FILE)
    sheet = workbook.active
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")

    passed = 0
    try:
        with webdriver.Chrome(options=options) as browser:
            for row, test_case in enumerate(TEST_CASES, start=8):
                started = perf_counter()
                try:
                    browser.get(LOGIN_PAGE.as_uri())
                    username = browser.find_element(By.ID, "username")
                    password = browser.find_element(By.ID, "password")
                    username.send_keys(test_case["username"])
                    password.send_keys(test_case["password"])
                    browser.find_element(By.CSS_SELECTOR, "button[type='submit']").click()
                    actual = browser.find_element(By.ID, "message").text
                    status = "PASS" if actual == test_case["message"] else "FAIL"
                    if status == "PASS":
                        passed += 1
                    actual = f"{actual} ({perf_counter() - started:.3f}s)"
                except Exception as error:
                    actual = f"Execution error: {type(error).__name__}: {error}"
                    status = "FAIL"
                sheet.cell(row=row, column=7, value=actual)
                sheet.cell(row=row, column=8, value=status)
    finally:
        sheet["K3"] = passed
        sheet["K4"] = len(TEST_CASES) - passed
        sheet["C13"] = (
            f"Executed {len(TEST_CASES)} Selenium test cases: {passed} passed, "
            f"{len(TEST_CASES) - passed} failed. The page is a local HTML demo; "
            "it does not connect to a server or database."
        )
        workbook.save(REPORT_FILE)

    print(f"Report saved to: {REPORT_FILE}")
    print(f"Passed: {passed}/{len(TEST_CASES)}")
    if passed != len(TEST_CASES):
        raise SystemExit(1)


def format_report():
    workbook = load_workbook(REPORT_FILE)
    sheet = workbook.active
    header_fill = PatternFill("solid", fgColor="D9E2F3")
    for cell in sheet[7][1:8]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in range(8, 8 + len(TEST_CASES)):
        sheet.cell(row=row, column=8).font = Font(
            bold=True,
            color="008000" if sheet.cell(row=row, column=8).value == "PASS" else "C00000",
        )
        for cell in sheet[row][1:8]:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    sheet["B1"].font = Font(bold=True, size=14)
    sheet["J1"].font = Font(bold=True, size=12)
    for row in range(2, 5):
        sheet.cell(row=row, column=10).font = Font(bold=True)
    for cell in ("B13",):
        sheet[cell].font = Font(bold=True)
    for column, width in {
        2: 12,
        3: 43,
        4: 22,
        5: 24,
        6: 48,
        7: 55,
        8: 12,
        10: 18,
        11: 12,
    }.items():
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.row_dimensions[7].height = 30
    for row in range(8, 8 + len(TEST_CASES)):
        sheet.row_dimensions[row].height = 54
    sheet.freeze_panes = "B8"
    sheet.auto_filter.ref = f"B7:H{7 + len(TEST_CASES)}"
    workbook.save(REPORT_FILE)


if __name__ == "__main__":
    create_report_template()
    execute_cases()
    format_report()
