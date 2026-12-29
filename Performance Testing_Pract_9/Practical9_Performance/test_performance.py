"""Measure local page navigation timings in Chrome and create an Excel report."""

import math
import time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.support.ui import WebDriverWait


PROJECT_DIR = Path(__file__).resolve().parent
HTML_FILE = PROJECT_DIR / "performance_test.html"
REPORT_FILE = PROJECT_DIR / "Practical9_Performance_Testing_Results.xlsx"
NUMBER_OF_RUNS = 5
PERFORMANCE_THRESHOLD_MS = 3000
WAIT_TIMEOUT_SECONDS = 15


def safe_timing_delta(timing, end_key, start_key):
    """Return a valid timing difference, or zero when browser data is unavailable."""
    end_value = timing.get(end_key)
    start_value = timing.get(start_key)

    if not isinstance(end_value, (int, float)) or not isinstance(
        start_value, (int, float)
    ):
        print(
            "Warning: Chrome did not provide {!r} or {!r}; recording 0.00 ms.".format(
                end_key, start_key
            )
        )
        return 0.0

    if not math.isfinite(end_value) or not math.isfinite(start_value):
        print("Warning: Chrome provided invalid timing data; recording 0.00 ms.")
        return 0.0

    difference = end_value - start_value
    if difference < 0:
        print("Warning: Chrome provided a negative timing; recording 0.00 ms.")
        return 0.0

    return round(difference, 2)


def wait_for_page_and_read_timings(driver):
    """Wait for the local page and return its actual Navigation Timing values."""
    wait = WebDriverWait(driver, WAIT_TIMEOUT_SECONDS)
    wait.until(
        lambda browser: browser.execute_script("return document.readyState")
        == "complete"
    )
    wait.until(
        lambda browser: browser.execute_script(
            "const entries = performance.getEntriesByType('navigation');"
            "return entries.length > 0 && entries[0].loadEventEnd > 0;"
        )
    )

    timing = driver.execute_script(
        "const entry = performance.getEntriesByType('navigation')[0];"
        "if (!entry) return null;"
        "return {"
        "  requestStart: entry.requestStart,"
        "  responseStart: entry.responseStart,"
        "  startTime: entry.startTime,"
        "  domContentLoadedEventEnd: entry.domContentLoadedEventEnd,"
        "  loadEventEnd: entry.loadEventEnd,"
        "  domComplete: entry.domComplete"
        "};"
    )
    if not timing:
        raise RuntimeError("Chrome did not return a Navigation Timing entry.")

    return {
        "response_time": safe_timing_delta(
            timing, "responseStart", "requestStart"
        ),
        "dom_content_loaded_time": safe_timing_delta(
            timing, "domContentLoadedEventEnd", "startTime"
        ),
        "page_load_time": safe_timing_delta(timing, "loadEventEnd", "startTime"),
        "dom_complete_time": safe_timing_delta(timing, "domComplete", "startTime"),
    }


def apply_table_borders(sheet, min_row, max_row, min_column, max_column):
    thin_gray = Side(style="thin", color="B7C9D6")
    border = Border(
        left=thin_gray,
        right=thin_gray,
        top=thin_gray,
        bottom=thin_gray,
    )
    for row in sheet.iter_rows(
        min_row=min_row,
        max_row=max_row,
        min_col=min_column,
        max_col=max_column,
    ):
        for cell in row:
            cell.border = border


def create_excel_report(results):
    """Create the formatted results and performance summary worksheets."""
    workbook = Workbook()
    results_sheet = workbook.active
    results_sheet.title = "Test Results"
    summary_sheet = workbook.create_sheet("Performance Summary")

    dark_blue = "17365D"
    light_blue = "D9EAF7"
    white = "FFFFFF"
    pass_fill = "E2F0D9"
    fail_fill = "FCE4D6"
    thin_gray = Side(style="thin", color="B7C9D6")

    result_headers = [
        "TC ID",
        "Test Scenario",
        "Execution Number",
        "Response Time (ms)",
        "DOM Content Loaded Time (ms)",
        "Page Load Time (ms)",
        "DOM Complete Time (ms)",
        "Status",
    ]
    for column, heading in enumerate(result_headers, start=1):
        cell = results_sheet.cell(row=1, column=column, value=heading)
        cell.font = Font(bold=True, color=white)
        cell.fill = PatternFill("solid", fgColor=dark_blue)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_number, result in enumerate(results, start=2):
        values = [
            "PT01",
            "Measure local webpage performance",
            result["execution_number"],
            result["response_time"],
            result["dom_content_loaded_time"],
            result["page_load_time"],
            result["dom_complete_time"],
            result["status"],
        ]
        for column, value in enumerate(values, start=1):
            cell = results_sheet.cell(row=row_number, column=column, value=value)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if column in (4, 5, 6, 7):
                cell.number_format = "0.00"
            if column == 8:
                cell.font = Font(bold=True)
                cell.fill = PatternFill(
                    "solid", fgColor=pass_fill if value == "PASS" else fail_fill
                )

    apply_table_borders(results_sheet, 1, len(results) + 1, 1, len(result_headers))
    results_sheet.freeze_panes = "A2"
    results_sheet.auto_filter.ref = "A1:H{}".format(len(results) + 1)
    results_sheet.row_dimensions[1].height = 36
    result_widths = [12, 38, 18, 21, 31, 22, 24, 12]
    for column, width in enumerate(result_widths, start=1):
        results_sheet.column_dimensions[get_column_letter(column)].width = width

    page_load_times = [result["page_load_time"] for result in results]
    overall_result = (
        "PASS" if all(result["status"] == "PASS" for result in results) else "FAIL"
    )
    summary_rows = [
        ("Total Executions", len(results)),
        (
            "Average Page Load Time (ms)",
            round(sum(page_load_times) / len(page_load_times), 2),
        ),
        ("Minimum Page Load Time (ms)", min(page_load_times)),
        ("Maximum Page Load Time (ms)", max(page_load_times)),
        ("Performance Threshold (ms)", PERFORMANCE_THRESHOLD_MS),
        ("Overall Result", overall_result),
    ]

    for column, heading in enumerate(("Metric", "Value"), start=1):
        cell = summary_sheet.cell(row=1, column=column, value=heading)
        cell.font = Font(bold=True, color=white)
        cell.fill = PatternFill("solid", fgColor=dark_blue)
        cell.alignment = Alignment(horizontal="center")

    for row_number, (metric, value) in enumerate(summary_rows, start=2):
        label_cell = summary_sheet.cell(row=row_number, column=1, value=metric)
        value_cell = summary_sheet.cell(row=row_number, column=2, value=value)
        label_cell.font = Font(bold=True)
        label_cell.fill = PatternFill("solid", fgColor=light_blue)
        if metric != "Total Executions" and metric != "Performance Threshold (ms)":
            if metric != "Overall Result":
                value_cell.number_format = "0.00"
        if metric == "Overall Result":
            value_cell.font = Font(bold=True)
            value_cell.fill = PatternFill(
                "solid", fgColor=pass_fill if value == "PASS" else fail_fill
            )
        label_cell.alignment = Alignment(vertical="center", wrap_text=True)
        value_cell.alignment = Alignment(vertical="center", wrap_text=True)

    apply_table_borders(summary_sheet, 1, len(summary_rows) + 1, 1, 2)
    summary_sheet.column_dimensions["A"].width = 38
    summary_sheet.column_dimensions["B"].width = 30
    summary_sheet.freeze_panes = "A2"

    workbook.save(REPORT_FILE)


def run_performance_test():
    if not HTML_FILE.is_file():
        raise FileNotFoundError(
            "Could not find the test webpage: {}".format(HTML_FILE)
        )

    page_url = HTML_FILE.as_uri()
    chrome_options = webdriver.ChromeOptions()
    driver = None
    results = []

    try:
        driver = webdriver.Chrome(options=chrome_options)
        driver.set_page_load_timeout(WAIT_TIMEOUT_SECONDS)

        for execution_number in range(1, NUMBER_OF_RUNS + 1):
            if execution_number == 1:
                driver.get(page_url)
            else:
                driver.refresh()

            timings = wait_for_page_and_read_timings(driver)
            timings["execution_number"] = execution_number
            timings["status"] = (
                "PASS"
                if timings["page_load_time"] < PERFORMANCE_THRESHOLD_MS
                else "FAIL"
            )
            results.append(timings)
            print(
                "Run {}/{} | Response: {:.2f} ms | DOM Content Loaded: {:.2f} ms "
                "| Page Load: {:.2f} ms | DOM Complete: {:.2f} ms | {}".format(
                    execution_number,
                    NUMBER_OF_RUNS,
                    timings["response_time"],
                    timings["dom_content_loaded_time"],
                    timings["page_load_time"],
                    timings["dom_complete_time"],
                    timings["status"],
                ),
                flush=True,
            )

            if execution_number < NUMBER_OF_RUNS:
                time.sleep(1)
    finally:
        if driver is not None:
            driver.quit()

    if len(results) != NUMBER_OF_RUNS:
        raise RuntimeError(
            "Expected {} measurements, but collected {}.".format(
                NUMBER_OF_RUNS, len(results)
            )
        )

    create_excel_report(results)
    page_load_times = [result["page_load_time"] for result in results]
    print("\nPerformance Summary")
    print("Total Executions: {}".format(len(results)))
    print(
        "Average Page Load Time: {:.2f} ms".format(
            sum(page_load_times) / len(page_load_times)
        )
    )
    print("Minimum Page Load Time: {:.2f} ms".format(min(page_load_times)))
    print("Maximum Page Load Time: {:.2f} ms".format(max(page_load_times)))
    print("Performance Threshold: {} ms".format(PERFORMANCE_THRESHOLD_MS))
    print(
        "Overall Result: {}".format(
            "PASS" if all(result["status"] == "PASS" for result in results) else "FAIL"
        )
    )
    print("Excel report saved to: {}".format(REPORT_FILE))
    print("Note: 3000 ms is an example threshold for this practical.")


if __name__ == "__main__":
    try:
        run_performance_test()
    except TimeoutException as error:
        raise SystemExit(
            "Performance test timed out while loading the local page: {}".format(error)
        ) from error
    except WebDriverException as error:
        raise SystemExit(
            "Could not run Chrome through Selenium. Check that Google Chrome is "
            "installed and try again. Details: {}".format(error)
        ) from error
    except (FileNotFoundError, PermissionError, OSError, RuntimeError) as error:
        raise SystemExit("Performance test failed: {}".format(error)) from error
