# BCA Software Testing - Practical 9: Performance Testing

This project measures the loading performance of a local HTML page using
Python, Selenium WebDriver, Chrome, and Chrome's Navigation Timing API. The
page and its image are local; no external website is used.

## Open in VS Code

1. Open VS Code.
2. Select **File > Open Folder**.
3. Open the `Practical9_Performance` folder.

You can also open `performance_test.html` directly in Chrome to view the sample
page. Its illustration is embedded in the HTML, so it does not need a separate
image file.
If the `python` command is not available on Windows, use `py` in its place.

## Install dependencies

Open the VS Code terminal in this folder and run:

```powershell
python -m pip install -r requirements.txt
```

On Windows systems where `python` is not recognized, use:

```powershell
py -m pip install -r requirements.txt
```

## Run the performance test

Run:

```powershell
python test_performance.py
```

If `python` is not recognized, run:

```powershell
py test_performance.py
```

Chrome opens the local HTML file, waits for the page to finish loading, and
measures it five times. Selenium Manager automatically manages ChromeDriver.
The measurements are printed in the terminal.

## Excel report

After all five measurements complete, the script creates
`Practical9_Performance_Testing_Results.xlsx` in this folder. It contains:

- **Test Results:** the individual timing measurements and PASS/FAIL status.
- **Performance Summary:** execution count, average, minimum, maximum, threshold,
  and overall result.

The example threshold is 3000 milliseconds: a page load below 3000 ms passes;
otherwise it fails. This is an example threshold for this practical, not a
universal performance standard.
