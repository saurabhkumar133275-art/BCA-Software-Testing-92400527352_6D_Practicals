"""Measure local Chrome page navigation timings and create an Excel report."""

import argparse
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Thread
import math
import time

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait


BASE_DIR = Path(__file__).resolve().parent
PAGE_FILE = BASE_DIR / "performance_test.html"
REPORT_FILE = BASE_DIR / "Practical9_Performance_Testing_Results.xlsx"
RUN_COUNT = 5
THRESHOLD_MS = 3000
TEST_CASE_ID = "PT01"


class LocalPageHandler(SimpleHTTPRequestHandler):
    """Serve the sample files locally without retaining browser-cache copies."""

    def end_headers(self):
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
        super().end_headers()

    def log_message(self, format_string, *args):
        pass


def start_local_server():
    handler = partial(LocalPageHandler, directory=str(BASE_DIR))
    server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    thread = Thread(target=server.serve_forever, daemon=True)
    thread.start()
    return server, thread


def measure_navigation(driver, url, execution_number):
    """Navigate once and return timings, in milliseconds, from Chrome."""
    driver.get("{}?execution={}".format(url, execution_number))
    WebDriverWait(driver, 10).until(
        lambda browser: browser.execute_script(
            "return performance.getEntriesByType('navigation')[0].loadEventEnd > 0"
        )
    )
    timing = driver.execute_script(
        "return performance.getEntriesByType('navigation')[0].toJSON()"
    )

    measurements = {
        "page_load": timing["loadEventEnd"] - timing["startTime"],
        "dom_content_loaded": (
            timing["domContentLoadedEventEnd"] - timing["startTime"]
        ),
        "response": timing["responseStart"] - timing["requestStart"],
        "dom_complete": timing["domComplete"] - timing["startTime"],
    }
    for metric, value in measurements.items():
        if not math.isfinite(value) or value < 0:
            raise RuntimeError(
                "Chrome returned an invalid {} timing: {!r}".format(metric, value)
            )
        measurements[metric] = round(value, 2)
    return measurements


def build_report(results):
    workbook = Workbook()
    results_sheet = workbook.active
    results_sheet.title = "Performance Test Results"
    summary_sheet = workbook.create_sheet("Performance Summary")

    navy = "17365D"
    blue = "D9EAF7"
    pale_blue = "EAF2F8"
    white = "FFFFFF"
    green = "E2F0D9"
    red = "FCE4D6"

    results_sheet.merge_cells("A1:H1")
    results_sheet["A1"] = "SOFTWARE TESTING - PRACTICAL 9"
    results_sheet["A1"].font = Font(bold=True, size=16, color=white)
    results_sheet["A1"].fill = PatternFill("solid", fgColor=navy)
    results_sheet["A1"].alignment = Alignment(horizontal="center")

    metadata = [
        ("Subject", "Software Testing"),
        ("Subject Code", "05BC3601"),
        ("Practical", "Performance Testing"),
        ("Aim", "Measure local web-page response and loading timings in Chrome."),
    ]
    for row_number, (label, value) in enumerate(metadata, start=2):
        results_sheet.cell(row_number, 1, label).font = Font(bold=True)
        results_sheet.merge_cells(
            start_row=row_number, start_column=2, end_row=row_number, end_column=8
        )
        results_sheet.cell(row_number, 2, value)

    passed = sum(result["status"] == "PASS" for result in results)
    results_sheet.merge_cells("J1:K1")
    results_sheet["J1"] = "Execution Summary"
    results_sheet["J1"].font = Font(bold=True, color=white)
    results_sheet["J1"].fill = PatternFill("solid", fgColor=navy)
    for row_number, (label, value) in enumerate(
        (("Total", len(results)), ("Passed", passed), ("Failed", len(results) - passed)),
        start=2,
    ):
        results_sheet.cell(row_number, 10, label).font = Font(bold=True)
        results_sheet.cell(row_number, 11, value)

    headers = [
        "TC ID",
        "Test Scenario",
        "Execution Number",
        "Page Load Time (ms)",
        "DOM Content Loaded Time (ms)",
        "Response Time (ms)",
        "DOM Complete Time (ms)",
        "Status",
    ]
    header_row = 7
    for column, heading in enumerate(headers, start=1):
        cell = results_sheet.cell(header_row, column, heading)
        cell.font = Font(bold=True, color=white)
        cell.fill = PatternFill("solid", fgColor=navy)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_number, result in enumerate(results, start=header_row + 1):
        values = [
            TEST_CASE_ID,
            "Measure local page navigation performance",
            result["execution"],
            result["page_load"],
            result["dom_content_loaded"],
            result["response"],
            result["dom_complete"],
            result["status"],
        ]
        for column, value in enumerate(values, start=1):
            cell = results_sheet.cell(row_number, column, value)
            cell.fill = PatternFill(
                "solid", fgColor=green if result["status"] == "PASS" else red
            )
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    conclusion_row = header_row + len(results) + 2
    results_sheet.merge_cells(
        start_row=conclusion_row,
        start_column=1,
        end_row=conclusion_row,
        end_column=8,
    )
    results_sheet.cell(
        conclusion_row,
        1,
        "Conclusion: The page was measured in Chrome for five separate navigations. "
        "The 3-second limit is an example threshold for this practical, not a "
        "universal performance standard.",
    ).alignment = Alignment(wrap_text=True, vertical="top")

    page_load_times = [result["page_load"] for result in results]
    overall_result = "PASS" if all(result["status"] == "PASS" for result in results) else "FAIL"
    summary_sheet.merge_cells("A1:B1")
    summary_sheet["A1"] = "PRACTICAL 9 - PERFORMANCE SUMMARY"
    summary_sheet["A1"].font = Font(bold=True, size=15, color=white)
    summary_sheet["A1"].fill = PatternFill("solid", fgColor=navy)
    summary_sheet["A1"].alignment = Alignment(horizontal="center")
    summary_sheet["A3"] = "Metric"
    summary_sheet["B3"] = "Value"
    for cell in summary_sheet[3]:
        cell.font = Font(bold=True, color=white)
        cell.fill = PatternFill("solid", fgColor=navy)

    summary_values = [
        ("Total Executions", len(results)),
        ("Average Page Load Time (ms)", round(sum(page_load_times) / len(page_load_times), 2)),
        ("Minimum Page Load Time (ms)", min(page_load_times)),
        ("Maximum Page Load Time (ms)", max(page_load_times)),
        (
            "Performance Threshold",
            "3000 ms (example for this practical; not a universal standard)",
        ),
        ("Overall Result", overall_result),
    ]
    for row_number, (label, value) in enumerate(summary_values, start=4):
        summary_sheet.cell(row_number, 1, label).font = Font(bold=True)
        summary_sheet.cell(row_number, 2, value)
        summary_sheet.cell(row_number, 1).fill = PatternFill("solid", fgColor=pale_blue)
        summary_sheet.cell(row_number, 2).alignment = Alignment(wrap_text=True)

    summary_sheet["A12"] = "Evaluation Criteria"
    summary_sheet["A12"].font = Font(bold=True)
    summary_sheet["B12"] = (
        "PASS when Page Load Time is below 3000 ms; otherwise FAIL. "
        "Overall PASS requires all five executions to pass."
    )
    summary_sheet["B12"].alignment = Alignment(wrap_text=True, vertical="top")

    widths = [12, 42, 18, 21, 29, 20, 23, 12]
    for column, width in enumerate(widths, start=1):
        results_sheet.column_dimensions[get_column_letter(column)].width = width
    results_sheet.column_dimensions["I"].width = 3
    results_sheet.column_dimensions["J"].width = 16
    results_sheet.column_dimensions["K"].width = 12
    results_sheet.row_dimensions[header_row].height = 42
    results_sheet.row_dimensions[conclusion_row].height = 42
    summary_sheet.column_dimensions["A"].width = 34
    summary_sheet.column_dimensions["B"].width = 72
    summary_sheet.row_dimensions[12].height = 48
    results_sheet.freeze_panes = "A8"
    results_sheet.auto_filter.ref = "A7:H{}".format(header_row + len(results))
    workbook.save(REPORT_FILE)


def main(show_browser=False):
    if not PAGE_FILE.is_file():
        raise FileNotFoundError("Required local page not found: {}".format(PAGE_FILE))

    server, server_thread = start_local_server()
    driver = None
    results = []
    try:
        page_url = "http://127.0.0.1:{}/performance_test.html".format(
            server.server_address[1]
        )
        options = webdriver.ChromeOptions()
        if not show_browser:
            options.add_argument("--headless=new")
        options.add_argument("--disable-gpu")
        driver = webdriver.Chrome(options=options)
        driver.set_page_load_timeout(30)

        for execution_number in range(1, RUN_COUNT + 1):
            print("Opening the local page in Chrome: run {}/{}".format(
                execution_number, RUN_COUNT
            ), flush=True)
            measurements = measure_navigation(driver, page_url, execution_number)
            measurements["execution"] = execution_number
            measurements["status"] = (
                "PASS" if measurements["page_load"] < THRESHOLD_MS else "FAIL"
            )
            results.append(measurements)
            print(
                "Run {}: load={:.2f} ms, DOMContentLoaded={:.2f} ms, "
                "response={:.2f} ms, DOMComplete={:.2f} ms, {}".format(
                    execution_number,
                    measurements["page_load"],
                    measurements["dom_content_loaded"],
                    measurements["response"],
                    measurements["dom_complete"],
                    measurements["status"],
                )
            )
            if show_browser:
                time.sleep(2)
    finally:
        if driver is not None:
            driver.quit()
        server.shutdown()
        server.server_close()
        server_thread.join(timeout=2)

    if len(results) != RUN_COUNT:
        raise RuntimeError(
            "Expected {} measurements, but collected {}.".format(
                RUN_COUNT, len(results)
            )
        )

    build_report(results)
    average_load = sum(result["page_load"] for result in results) / RUN_COUNT
    print("Average page load time: {:.2f} ms".format(average_load))
    print("Excel report created: {}".format(REPORT_FILE))
    print("The 3000 ms threshold is an example for this practical, not a universal standard.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Measure local Chrome page performance five times."
    )
    parser.add_argument(
        "--show-browser",
        action="store_true",
        help="Show Chrome and pause briefly after each measurement.",
    )
    main(show_browser=parser.parse_args().show_browser)
