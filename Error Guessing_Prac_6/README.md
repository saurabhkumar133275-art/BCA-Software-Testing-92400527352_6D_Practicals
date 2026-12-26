# Software Testing - Practical 6: Error Guessing

This practical uses Selenium to exercise two error-guessing cases on a local
login-form demo and writes execution results to `test_results.xlsx`.

## Test cases

- TC01: Submit a 256-character username and verify the form gives a clear
  maximum-length validation message.
- TC02: Submit SQL-injection-like characters in the password and verify login
  is rejected with a generic invalid-credentials message.
- TC03: Valid-login control case to confirm the demo form is working.

The HTML page is a front-end demonstration only. It has no server or database,
so the SQL-like input case checks that the demo does not accept the string as
valid credentials; it does not assess database security.

## Run

Install the requirements in your Python environment:

```powershell
python -m pip install -r requirements.txt
```

Run the test script:

```powershell
python error_guessing_test.py
```

Selenium Manager may download a compatible Chrome driver on the first run.
The script runs Chrome headlessly and creates or updates `test_results.xlsx`
in this folder.
