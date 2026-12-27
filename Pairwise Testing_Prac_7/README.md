# Practical 7: Pairwise Testing

**Subject:** Software Testing  
**Subject Code:** 05BC3601  
**Aim:** Generate a compact set of form tests that covers every value pair, execute it in Chrome, and save the results in Excel.

The form contains four two-valued factors: Browser, Operating System, User Type, and Login Status. `allpairspy` generates the test cases; the generator independently checks every pair of factor values before saving them. No test combinations are manually listed.

## Requirements

- Python 3.10 or newer
- Google Chrome installed
- Internet access the first time Selenium Manager needs to resolve a Chrome driver

Selenium Manager, included with Selenium, handles ChromeDriver automatically.

## Run in VS Code

Open this folder in VS Code, then open a terminal in the project folder:

1. (Optional) Create and activate a virtual environment:

   ```powershell
   py -m venv .venv
   .venv\Scripts\Activate.ps1
   ```

2. Install the required Python packages:

   ```powershell
   py -m pip install -r requirements.txt
   ```

3. Generate and verify the pairwise test cases:

   ```powershell
   py generate_pairwise.py
   ```

   This prints the number of cases and coverage result, and creates `pairwise_cases.json`.
   The script exits with an error if any value pair is missing.

4. Execute all generated cases in Chrome and create the Excel report:

   ```powershell
   py test_pairwise.py
   ```

5. Open `Practical7_Pairwise_Results.xlsx` in Excel or VS Code.

## Output

- `pairwise_form.html` — the form under test
- `pairwise_cases.json` — generated cases (created by the generator)
- `Practical7_Pairwise_Results.xlsx` — execution results and coverage summary (created by the Selenium run)

The workbook's **Test Case Results** sheet follows the practical-report style: subject/practical details, a test-case table, and Total/Passed/Failed counts. **Pairwise Coverage** shows the generated case count, total and covered pairs, missing pairs, percentage, and final coverage status. Execution statuses come from comparing the webpage's actual result with the expected result.
