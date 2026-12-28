import os
import socket
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as expected_conditions
from selenium.webdriver.support.ui import WebDriverWait


PROJECT_DIR = Path(__file__).resolve().parent
REPORT_PATH = PROJECT_DIR / "Practical8_Security_Testing_Results.xlsx"
DEMO_USERNAME = "admin"
DEMO_PASSWORD = "12345"
SESSION_TIMEOUT_SECONDS = 10
INVALID_CREDENTIALS_MESSAGE = "Invalid username or password."
SESSION_EXPIRED_MESSAGE = "Your session has expired. Please log in again."
LOGOUT_MESSAGE = "You have been logged out."


@dataclass(frozen=True)
class SqlTestCase:
    tc_id: str
    scenario: str
    username: str
    password: str
    expected_result: str
    expect_success: bool


@dataclass(frozen=True)
class SessionTestCase:
    tc_id: str
    scenario: str
    action: str
    expected_result: str


def generate_sql_test_cases():
    """Build baseline and injection cases from the test-input definitions."""
    definitions = [
        (
            "Login with valid credentials",
            DEMO_USERNAME,
            DEMO_PASSWORD,
            "The dashboard opens for the valid demo user.",
            True,
        ),
        (
            "Login with an invalid username",
            "user1",
            DEMO_PASSWORD,
            "Login is rejected with an authentication error.",
            False,
        ),
        (
            "Login with an invalid password",
            DEMO_USERNAME,
            "99999",
            "Login is rejected with an authentication error.",
            False,
        ),
    ]

    injection_inputs = [
        ("' OR '1'='1' --", "tautology"),
        ("admin'--", "comment marker"),
    ]
    for payload, description in injection_inputs:
        definitions.append(
            (
                "SQL injection in username ({})".format(description),
                payload,
                "invalid",
                "Login is rejected with an authentication error.",
                False,
            )
        )
        definitions.append(
            (
                "SQL injection in password ({})".format(description),
                DEMO_USERNAME,
                payload,
                "Login is rejected with an authentication error.",
                False,
            )
        )

    return [
        SqlTestCase("TC{:02d}".format(index), *definition)
        for index, definition in enumerate(definitions, start=1)
    ]


def generate_session_test_cases():
    return [
        SessionTestCase(
            "TC01",
            "Access dashboard while session is active",
            "Log in with demo credentials and open the dashboard immediately.",
            "The authenticated user can access the dashboard.",
        ),
        SessionTestCase(
            "TC02",
            "Session expires after inactivity",
            "Log in, remain inactive for 10 seconds, then request the dashboard.",
            "Dashboard access is denied and login shows a session-expired message.",
        ),
        SessionTestCase(
            "TC03",
            "Logout terminates the session",
            "Log in, log out, then request the dashboard.",
            "Logout returns to login and dashboard access is denied.",
        ),
    ]


def find_free_port():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as server_socket:
        server_socket.bind(("127.0.0.1", 0))
        return server_socket.getsockname()[1]


def start_application(database_path, port):
    environment = os.environ.copy()
    environment["DATABASE_PATH"] = str(database_path)
    environment["SESSION_TIMEOUT_SECONDS"] = str(SESSION_TIMEOUT_SECONDS)
    environment["APP_PORT"] = str(port)
    process = subprocess.Popen(
        [sys.executable, str(PROJECT_DIR / "app.py")],
        cwd=str(PROJECT_DIR),
        env=environment,
    )
    base_url = "http://127.0.0.1:{}".format(port)
    deadline = time.monotonic() + 15

    try:
        while time.monotonic() < deadline:
            if process.poll() is not None:
                raise RuntimeError(
                    "Flask application stopped during startup (exit code {}).".format(
                        process.returncode
                    )
                )
            try:
                with urllib.request.urlopen(base_url + "/login", timeout=1):
                    return process, base_url
            except (urllib.error.URLError, TimeoutError):
                time.sleep(0.2)

        raise RuntimeError("Flask application did not become ready within 15 seconds.")
    except Exception:
        if process.poll() is None:
            process.terminate()
            process.wait(timeout=5)
        raise


def create_webdriver():
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    return webdriver.Chrome(options=options)


def prepare_login_page(driver, base_url):
    driver.delete_all_cookies()
    driver.get(base_url + "/login")
    driver.find_element(By.ID, "username").clear()
    driver.find_element(By.ID, "password").clear()


def run_sql_test_case(driver, base_url, test_case):
    prepare_login_page(driver, base_url)
    driver.find_element(By.ID, "username").send_keys(test_case.username)
    driver.find_element(By.ID, "password").send_keys(test_case.password)
    driver.find_element(By.ID, "login-button").click()

    wait = WebDriverWait(driver, 5)
    if test_case.expect_success:
        wait.until(
            expected_conditions.visibility_of_element_located(
                (By.ID, "dashboard-title")
            )
        )
        actual = "Login successful; dashboard opened."
        passed = urlparse(driver.current_url).path == "/dashboard"
    else:
        message = wait.until(
            expected_conditions.visibility_of_element_located(
                (By.ID, "flash-message")
            )
        ).text
        actual = "Login rejected; application displayed: {}".format(message)
        passed = (
            urlparse(driver.current_url).path == "/login"
            and message == INVALID_CREDENTIALS_MESSAGE
        )

    return {
        "tc_id": test_case.tc_id,
        "scenario": test_case.scenario,
        "username": test_case.username,
        "password": test_case.password,
        "expected_result": test_case.expected_result,
        "actual_result": actual,
        "status": "PASS" if passed else "FAIL",
    }


def login_to_dashboard(driver, base_url):
    prepare_login_page(driver, base_url)
    driver.find_element(By.ID, "username").send_keys(DEMO_USERNAME)
    driver.find_element(By.ID, "password").send_keys(DEMO_PASSWORD)
    driver.find_element(By.ID, "login-button").click()
    WebDriverWait(driver, 5).until(
        expected_conditions.visibility_of_element_located(
            (By.ID, "dashboard-title")
        )
    )


def run_active_session_case(driver, base_url, test_case):
    login_to_dashboard(driver, base_url)
    driver.get(base_url + "/dashboard")
    WebDriverWait(driver, 5).until(
        expected_conditions.visibility_of_element_located(
            (By.ID, "dashboard-username")
        )
    )
    actual = "Authenticated dashboard is accessible for user {}.".format(
        driver.find_element(By.ID, "dashboard-username").text
    )
    passed = urlparse(driver.current_url).path == "/dashboard"
    return session_result(test_case, actual, passed)


def run_session_timeout_case(driver, base_url, test_case):
    login_to_dashboard(driver, base_url)
    idle_started = time.monotonic()
    WebDriverWait(driver, SESSION_TIMEOUT_SECONDS + 3).until(
        lambda _driver: (
            time.monotonic() - idle_started >= SESSION_TIMEOUT_SECONDS + 0.25
        )
    )
    driver.get(base_url + "/dashboard")
    message = WebDriverWait(driver, 5).until(
        expected_conditions.visibility_of_element_located(
            (By.ID, "flash-message")
        )
    ).text
    passed = (
        urlparse(driver.current_url).path == "/login"
        and message == SESSION_EXPIRED_MESSAGE
    )
    actual = "Dashboard access denied; login displayed: {}".format(message)
    return session_result(test_case, actual, passed)


def run_logout_case(driver, base_url, test_case):
    login_to_dashboard(driver, base_url)
    driver.find_element(By.ID, "logout-button").click()
    message = WebDriverWait(driver, 5).until(
        expected_conditions.visibility_of_element_located(
            (By.ID, "flash-message")
        )
    ).text
    driver.get(base_url + "/dashboard")
    WebDriverWait(driver, 5).until(
        expected_conditions.presence_of_element_located((By.ID, "username"))
    )
    passed = (
        message == LOGOUT_MESSAGE
        and urlparse(driver.current_url).path == "/login"
    )
    actual = "Logout redirected to login; dashboard access was denied."
    return session_result(test_case, actual, passed)


def session_result(test_case, actual, passed):
    return {
        "tc_id": test_case.tc_id,
        "scenario": test_case.scenario,
        "action": test_case.action,
        "expected_result": test_case.expected_result,
        "actual_result": actual,
        "status": "PASS" if passed else "FAIL",
    }


def failed_result(test_case, error, session_test=False):
    result = {
        "tc_id": test_case.tc_id,
        "scenario": test_case.scenario,
        "expected_result": test_case.expected_result,
        "actual_result": "Test execution error: {}".format(error),
        "status": "FAIL",
    }
    if session_test:
        result["action"] = test_case.action
    else:
        result["username"] = test_case.username
        result["password"] = test_case.password
    return result


def style_sheet(sheet, title, headers, rows, conclusion):
    title_fill = PatternFill("solid", fgColor="1F4E78")
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    border_side = Side(style="thin", color="808080")
    cell_border = Border(
        left=border_side, right=border_side, top=border_side, bottom=border_side
    )

    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title_cell = sheet.cell(row=1, column=1, value=title)
    title_cell.font = Font(bold=True, color="FFFFFF", size=14)
    title_cell.fill = title_fill
    title_cell.alignment = Alignment(horizontal="center")

    metadata = [
        ("Subject", "Software Testing"),
        ("Subject Code", "05BC3601"),
        ("Practical", "Practical 8 - Security Testing"),
        ("Aim", "To test SQL injection protection and session timeout behavior."),
    ]
    for row_number, (label, value) in enumerate(metadata, start=2):
        sheet.cell(row=row_number, column=1, value=label).font = Font(bold=True)
        sheet.cell(row=row_number, column=2, value=value)

    summary_column = len(headers) + 3
    summary_header = sheet.cell(row=1, column=summary_column, value="Execution Summary")
    summary_header.font = Font(bold=True, color="FFFFFF")
    summary_header.fill = title_fill
    total = len(rows)
    passed = sum(row["status"] == "PASS" for row in rows)
    failed = total - passed
    for offset, (label, value) in enumerate(
        (("Total", total), ("Passed", passed), ("Failed", failed)), start=2
    ):
        sheet.cell(row=offset, column=summary_column, value=label).font = Font(
            bold=True
        )
        sheet.cell(row=offset, column=summary_column + 1, value=value)

    header_row = 7
    for column, header in enumerate(headers, start=1):
        cell = sheet.cell(row=header_row, column=column, value=header)
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.border = cell_border
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    for row_number, result in enumerate(rows, start=header_row + 1):
        data_keys = {
            "TC ID": "tc_id",
            "Test Scenario": "scenario",
            "Username": "username",
            "Password": "password",
            "Expected Result": "expected_result",
            "Actual Result": "actual_result",
            "Action Performed": "action",
            "Status": "status",
        }
        for column, header in enumerate(headers, start=1):
            cell = sheet.cell(
                row=row_number,
                column=column,
                value=result[data_keys[header]],
            )
            cell.border = cell_border
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if header == "Status":
                cell.font = Font(
                    bold=True,
                    color="008000" if result["status"] == "PASS" else "C00000",
                )

    conclusion_row = header_row + len(rows) + 2
    sheet.cell(row=conclusion_row, column=1, value="Conclusion").font = Font(
        bold=True
    )
    sheet.cell(
        row=conclusion_row,
        column=2,
        value=conclusion,
    ).alignment = Alignment(wrap_text=True, vertical="top")

    widths = {
        "TC ID": 12,
        "Test Scenario": 38,
        "Username": 26,
        "Password": 26,
        "Expected Result": 48,
        "Actual Result": 52,
        "Status": 12,
        "Action Performed": 58,
    }
    for column, header in enumerate(headers, start=1):
        sheet.column_dimensions[get_column_letter(column)].width = widths.get(
            header, 22
        )
    sheet.column_dimensions[get_column_letter(summary_column)].width = 18
    sheet.column_dimensions[get_column_letter(summary_column + 1)].width = 12
    sheet.freeze_panes = "A8"
    sheet.auto_filter.ref = "A{}:{}{}".format(
        header_row, get_column_letter(len(headers)), header_row + len(rows)
    )


def write_report(sql_results, session_results):
    workbook = Workbook()
    sql_sheet = workbook.active
    sql_sheet.title = "SQL Injection Testing"
    session_sheet = workbook.create_sheet("Session Timeout Testing")

    style_sheet(
        sql_sheet,
        "SOFTWARE TESTING - PRACTICAL 8: SQL INJECTION TESTING",
        [
            "TC ID",
            "Test Scenario",
            "Username",
            "Password",
            "Expected Result",
            "Actual Result",
            "Status",
        ],
        sql_results,
        "SQL injection and credential test cases were executed against the local demo login. "
        "Actual Result and Status are recorded from Selenium browser observations.",
    )
    style_sheet(
        session_sheet,
        "SOFTWARE TESTING - PRACTICAL 8: SESSION TIMEOUT TESTING",
        [
            "TC ID",
            "Test Scenario",
            "Action Performed",
            "Expected Result",
            "Actual Result",
            "Status",
        ],
        session_results,
        "Active-session access, inactivity expiry, and logout were checked using Selenium "
        "with the configured 10-second timeout.",
    )
    workbook.save(REPORT_PATH)


def main():
    sql_cases = generate_sql_test_cases()
    session_cases = generate_session_test_cases()
    sql_results = []
    session_results = []
    application_process = None
    driver = None
    failures = []

    try:
        with tempfile.TemporaryDirectory(prefix="practical8_security_") as temp_dir:
            database_path = Path(temp_dir) / "security_testing.db"
            port = find_free_port()
            application_process, base_url = start_application(database_path, port)

            try:
                driver = create_webdriver()
            except Exception as error:
                failures.append("Chrome WebDriver startup failed: {}".format(error))
                for test_case in sql_cases:
                    sql_results.append(
                        failed_result(
                            test_case,
                            "Chrome WebDriver startup failed: {}".format(error),
                        )
                    )
                for test_case in session_cases:
                    session_results.append(
                        failed_result(
                            test_case,
                            "Chrome WebDriver startup failed: {}".format(error),
                            session_test=True,
                        )
                    )
            else:
                for test_case in sql_cases:
                    try:
                        result = run_sql_test_case(driver, base_url, test_case)
                    except Exception as error:
                        failures.append("{}: {}".format(test_case.tc_id, error))
                        result = failed_result(test_case, error)
                    sql_results.append(result)

                session_runners = [
                    run_active_session_case,
                    run_session_timeout_case,
                    run_logout_case,
                ]
                for test_case, runner in zip(session_cases, session_runners):
                    try:
                        result = runner(driver, base_url, test_case)
                    except Exception as error:
                        failures.append("{}: {}".format(test_case.tc_id, error))
                        result = failed_result(test_case, error, session_test=True)
                    session_results.append(result)
    except Exception as error:
        failures.append("Flask application startup failed: {}".format(error))
        sql_results = [
            failed_result(test_case, error) for test_case in sql_cases
        ]
        session_results = [
            failed_result(test_case, error, session_test=True)
            for test_case in session_cases
        ]
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception as error:
                failures.append("Chrome WebDriver shutdown failed: {}".format(error))
        if application_process is not None and application_process.poll() is None:
            application_process.terminate()
            try:
                application_process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                application_process.kill()
                application_process.wait()
        write_report(sql_results, session_results)

    for result in sql_results + session_results:
        print("{} {} - {}".format(result["tc_id"], result["status"], result["scenario"]))
    print("Excel report generated: {}".format(REPORT_PATH))

    if failures or any(
        result["status"] == "FAIL" for result in sql_results + session_results
    ):
        for failure in failures:
            print("ERROR: {}".format(failure), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
