# Practical 1: Introduction to Test Cases - Login Form

This project automates the login-form test cases from Software Testing Practical 1 using Chrome and Selenium WebDriver. Results are saved to `test_results.xlsx` after each test case.

## Purpose of each file

- `login.html` - Responsive demo login page; the credentials are `admin` / `12345`.
- `test_login.py` - Opens Chrome, executes all six test cases, and compares actual output with expected output.
- `test_results.xlsx` - Excel report generated during the automation run, containing test details, PASS/FAIL status, and an execution summary.
- `requirements.txt` - Selenium WebDriver 4 and openpyxl dependencies.
- `README.md` - Setup and execution instructions.

## Setup and run (Windows PowerShell / VS Code Terminal)

Open a terminal in the project folder and run:

```powershell
py --version
py -m pip install -r requirements.txt
```

To open the login page manually:

```powershell
Start-Process .\login.html
```

To execute all test cases and generate/update the Excel report:

```powershell
py .\test_login.py
```

Selenium Manager manages ChromeDriver through Selenium 4, so you do not need to download ChromeDriver manually. The test runner opens the login page directly from the local file, so a separate web server is not required. Chrome must be installed, and an internet connection may be needed if Selenium Manager needs to resolve the driver.

To open the report:

```powershell
Invoke-Item .\test_results.xlsx
```

## Practical 1 test cases

The Excel report follows the supplied Practical 1 layout, including the subject details, aim, six test cases, and conclusion. It also retains an Execution Summary with total, passed, and failed counts. Empty form inputs are displayed as `(blank)` in the report.

Each case's status is based on the exact message returned by the browser and the expected behavior for that test case. A case is marked FAIL if the actual message does not match. The runner also exits with a non-zero code if any case fails.
