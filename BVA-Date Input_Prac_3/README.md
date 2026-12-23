# Practical 3: Boundary Value Analysis (Date Input)

This practical validates a date field against the inclusive range **01-01-2020
to 31-12-2030**. Selenium runs four boundary test cases in Chrome, and the
results are written to `Practical3_Date_BVA_Results.xlsx`.

## Requirements

- Python 3.9 or later
- Google Chrome
- Internet access the first time Selenium Manager needs to obtain a compatible
  ChromeDriver

## Setup

Open a terminal in this folder and install the Python packages:

```powershell
py -m pip install -r requirements.txt
```

## Run

```powershell
py test_date_input.py
```

The script opens Chrome in headless mode, executes TC01 through TC04 against
`date_input.html`, prints each actual result and PASS/FAIL status, and creates
`Practical3_Date_BVA_Results.xlsx` in this folder. The report's Actual Result
and Status values come from Selenium's observed page response.
