# Practical 9: Performance Testing

This practical measures the loading performance of a local sample page using
Python, Selenium WebDriver, Chrome, and Chrome's Navigation Timing API. The
page and its image are served from this computer, so their response timings do
not depend on an external website or internet speed.

## Requirements

- Python 3.9 or later
- Google Chrome
- Internet access for installing Python packages and, if needed, Selenium
  Manager's automatic ChromeDriver download

Selenium Manager manages ChromeDriver automatically; no manual driver download
or driver path is required.

## Run on Windows

Open PowerShell in this folder and run:

```powershell
python -m pip install -r requirements.txt
python test_performance.py
```

The script opens Chrome in headless mode, starts a temporary local web server,
and measures exactly five separate page navigations. It prints each execution
and creates `Practical9_Performance_Testing_Results.xlsx` in this folder.
Open the report in Excel with:

```powershell
Start-Process .\Practical9_Performance_Testing_Results.xlsx
```

For a live demonstration with a visible Chrome window and a short pause after
each measurement, run:

```powershell
python test_performance.py --show-browser
```

## Measurements and evaluation

- **Page Load Time:** `loadEventEnd - startTime`
- **DOM Content Loaded Time:** `domContentLoadedEventEnd - startTime`
- **Response Time:** `responseStart - requestStart`
- **DOM Complete Time:** `domComplete - startTime`

All timings come from Chrome's real Navigation Timing API values and are
reported in milliseconds. Each execution passes when its page load time is
below 3000 ms. The 3-second threshold is only an example criterion for this
practical, not a universal performance standard. The overall result passes
only when all five executions pass.

The Excel workbook contains **Performance Test Results** and
**Performance Summary** worksheets. The summary includes the average, minimum,
and maximum measured page load time, threshold, and overall result.
