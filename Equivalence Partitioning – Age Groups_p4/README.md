# Practical 4: Equivalence Partitioning (Age Group)

This practical uses a small HTML page and Selenium with Chrome to test the
three age equivalence partitions. The valid range is 18 to 60 years inclusive.

## Files

- `age_group.html` - age input, Submit button, and result message.
- `test_age_group.py` - runs TC01, TC02, and TC03 in Chrome and records the
  actual page result.
- `Practical4_Age_Equivalence_Results.xlsx` - generated after the test run.
- `requirements.txt` - required Python packages.

## Requirements

- Python 3.9 or later
- Google Chrome installed
- Internet access on the first run if Selenium Manager needs to obtain a
  compatible ChromeDriver

## Install and run

Open a terminal in this project folder and run:

```powershell
python -m pip install -r requirements.txt
python test_age_group.py
```

Selenium opens the local HTML page in Chrome, submits each of the three test
ages, and compares the displayed result with the expected result. The script
creates `Practical4_Age_Equivalence_Results.xlsx` in this folder with the
captured Actual Result and a PASS or FAIL status for every case.
