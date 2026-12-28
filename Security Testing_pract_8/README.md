# Practical 8 - Security Testing

This practical tests a local Flask login application for SQL injection and
session-timeout behavior. Selenium drives Chrome, and the test runner generates
`Practical8_Security_Testing_Results.xlsx` with actual results and PASS/FAIL
statuses.

The demo account is `admin` / `12345`. The login uses a parameterized SQLite
query and a password hash. Test inputs are sent only to the local demonstration
application; they are not sent to any external website or database.

## Requirements

- Python 3.9 or newer
- Google Chrome
- Internet access on the first Selenium run if Selenium Manager needs to obtain
  a compatible ChromeDriver

## Run the practical on Windows

The files in `templates` are Flask/Jinja templates, not standalone HTML pages.
Do not double-click `login.html` or `dashboard.html`; start Flask and open the
local address in a browser instead.

1. Install the dependencies:

   ```powershell
   cd "D:\BCA_6D\ST\Practical\Security Testing_pract_8"
   py -m pip install -r requirements.txt
   ```

2. Start the Flask application in the first PowerShell window:

   ```powershell
   cd "D:\BCA_6D\ST\Practical\Security Testing_pract_8"
   py app.py
   ```

   Keep this window open. The application is available at
   `http://127.0.0.1:5000`; open that address in Chrome. The demo login creates
   a local SQLite database named `security_testing.db`.

3. In a second PowerShell window, run the Selenium tests:

   ```powershell
   cd "D:\BCA_6D\ST\Practical\Security Testing_pract_8"
   py test_security.py
   ```

   The test runner starts a separate local Flask process with a temporary
   database and a 10-second inactivity timeout. It uses Selenium Manager for
   ChromeDriver, then shuts down that test server. Stop the separately started
   application with Ctrl+C when finished.

4. Open the generated report:

   ```powershell
   Start-Process .\Practical8_Security_Testing_Results.xlsx
   ```

The report contains separate **SQL Injection Testing** and **Session Timeout
Testing** worksheets. The test runner exits with a non-zero status if any test
fails or the browser/application cannot start.

## Test coverage

- Valid and invalid login credentials
- SQL injection-style inputs in both username and password fields
- Dashboard access during an active session
- Denial of dashboard access and an expiry message after 10 seconds of
  inactivity
- Logout followed by a denied dashboard request

For demonstration only: configure the timeout with the
`SESSION_TIMEOUT_SECONDS` environment variable. Do not deploy the example
secret key, demo credentials, or development server as a production service.
