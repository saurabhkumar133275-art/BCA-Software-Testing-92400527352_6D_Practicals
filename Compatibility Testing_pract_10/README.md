# Practical 10: Compatibility Testing

## Aim

Execute the same seven test scenarios against the local webpage in Google
Chrome, Mozilla Firefox, and Microsoft Edge using Selenium WebDriver.

The webpage is self-contained and works without internet access. Selenium
Manager automatically locates or downloads the browser driver when required;
driver setup may require an internet connection.

## Requirements

- Python 3.9 or newer
- Google Chrome, Mozilla Firefox, and/or Microsoft Edge
- Internet access for Selenium Manager if a suitable driver is not already
  available

## Install dependencies

Open a terminal in this folder and run:

```powershell
python -m pip install -r requirements.txt
```

## Run the practical

```powershell
python test_compatibility.py
```

The script attempts every browser and writes
`Practical10_Compatibility_Results.xlsx` in this folder. The workbook contains
the individual results for all 21 browser/test-case combinations and a
calculated browser summary. If a browser is missing or its WebDriver cannot
start, its seven executions are recorded as `BLOCKED` with the startup error.
