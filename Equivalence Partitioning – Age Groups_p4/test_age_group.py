"""Run the Practical 4 age equivalence-partitioning cases in Chrome."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait


PROJECT_DIR = Path(__file__).resolve().parent
HTML_FILE = PROJECT_DIR / "age_group.html"
REPORT_FILE = PROJECT_DIR / "Practical4_Age_Equivalence_Results.xlsx"

# One representative value is used from each age equivalence partition.
TEST_CASES = [
    ("TC01", "Age below lower limit", 17, "Invalid age"),
    ("TC02", "Age within valid range", 30, "Eligible age group"),
    ("TC03", "Age above upper limit", 61, "Invalid age"),
]


def create_excel_report(results):
    """Write the captured Selenium results and execution summary to Excel."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Practical 4 - Age Group"

    sheet.merge_cells("A1:F1")
    sheet["A1"] = "SOFTWARE TESTING - PRACTICAL 4"
    sheet["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    sheet["A1"].alignment = Alignment(horizontal="center")

    sheet["A2"] = "Subject"
    sheet["B2"] = "Software Testing"
    sheet["A3"] = "Subject Code"
    sheet["B3"] = "05BC3601"
    sheet["A4"] = "Practical"
    sheet["B4"] = "Equivalence Partitioning - Age Group"
    sheet["A5"] = "Aim"
    sheet["B5"] = "Test age values below, within, and above the valid age range."
    sheet.merge_cells("B5:F5")

    passed = sum(result["status"] == "PASS" for result in results)
    sheet["H1"] = "Execution Summary"
    sheet["H1"].font = Font(bold=True, color="FFFFFF")
    sheet["H1"].fill = PatternFill("solid", fgColor="1F4E78")
    sheet["H2"] = "Total"
    sheet["I2"] = len(results)
    sheet["H3"] = "Passed"
    sheet["I3"] = passed
    sheet["H4"] = "Failed"
    sheet["I4"] = len(results) - passed

    headers = [
        "TC ID",
        "Test Scenario",
        "Input Age",
        "Expected Result",
        "Actual Result",
        "Status",
    ]
    header_row = 7
    for column, heading in enumerate(headers, start=1):
        cell = sheet.cell(row=header_row, column=column, value=heading)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center")

    for row, result in enumerate(results, start=header_row + 1):
        for column, key in enumerate(
            ("tc_id", "scenario", "age", "expected", "actual", "status"),
            start=1,
        ):
            sheet.cell(row=row, column=column, value=result[key])

    column_widths = {"A": 12, "B": 32, "C": 13, "D": 24, "E": 24, "F": 12}
    for column, width in column_widths.items():
        sheet.column_dimensions[column].width = width
    sheet.column_dimensions["H"].width = 20
    sheet.column_dimensions["I"].width = 12
    sheet.freeze_panes = "A8"
    sheet.auto_filter.ref = f"A{header_row}:F{header_row + len(results)}"

    conclusion_row = header_row + len(results) + 2
    sheet.cell(
        row=conclusion_row,
        column=1,
        value=(
            f"Conclusion: {passed} of {len(results)} age-group test cases passed. "
            "Actual results were captured from the page during Selenium execution."
        ),
    )
    sheet.merge_cells(
        start_row=conclusion_row,
        start_column=1,
        end_row=conclusion_row,
        end_column=6,
    )
    workbook.save(REPORT_FILE)


def main():
    """Execute the three specified cases and generate the Excel report."""
    if not HTML_FILE.is_file():
        raise FileNotFoundError(f"HTML page not found: {HTML_FILE}")

    driver = webdriver.Chrome()
    try:
        driver.get(HTML_FILE.as_uri())
        wait = WebDriverWait(driver, 10)
        results = []

        for tc_id, scenario, age, expected in TEST_CASES:
            age_input = driver.find_element(By.ID, "age")
            result_element = driver.find_element(By.ID, "result")

            # Clear the previous message so the wait observes this submission.
            driver.execute_script("arguments[0].textContent = '';", result_element)
            age_input.clear()
            age_input.send_keys(str(age))
            driver.find_element(By.CSS_SELECTOR, "button[type='submit']").click()

            actual = wait.until(
                lambda browser: browser.find_element(By.ID, "result").text.strip()
                or False
            )
            status = "PASS" if actual == expected else "FAIL"
            results.append(
                {
                    "tc_id": tc_id,
                    "scenario": scenario,
                    "age": age,
                    "expected": expected,
                    "actual": actual,
                    "status": status,
                }
            )
            print(f"{tc_id}: expected={expected!r}, actual={actual!r}, {status}")

        create_excel_report(results)
        print(f"Excel report saved to: {REPORT_FILE}")
    finally:
        driver.quit()


if __name__ == "__main__":
    main()
