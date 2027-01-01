# FU-GLIDE HRMS

A Flask-based employee management starter application for FU-GLIDE Innovation Intelligence Network. It uses MongoDB Atlas for persistence and includes role-based sign-in, employee profiles, payroll and payslips, attendance, a manager-to-HR leave workflow, and CSV/Excel reports.

## 1. Install the software

1. Install **Python 3.11 or newer** from [python.org](https://www.python.org/downloads/) and enable the option to add Python to PATH.
2. Install **Visual Studio Code** and its Microsoft **Python** extension.
3. Create a MongoDB Atlas project and cluster. Add a database user and allow the development machine's IP address in Network Access.
4. Open this project folder in VS Code (`File → Open Folder`).

## 2. Configure MongoDB Atlas

In Atlas, open the cluster's **Connect → Drivers** dialog and copy the Python connection string. Replace the database username, password, and cluster host. URL-encode special characters in the password. Give the database user access only to the HRMS database.

## 3. Configure and install the app

Open the VS Code terminal (`Terminal → New Terminal`) in the project folder. Run these PowerShell commands:

```powershell
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements-dev.txt
if (-not (Test-Path .env)) { New-Item -ItemType File -Path .env }
```

Open `.env` in VS Code and add these settings:

- `SECRET_KEY`: a long, unique random value.
- `MONGODB_URI`: the Atlas connection string copied from the cluster's Drivers page.
- `MONGODB_DATABASE`: `fuglide_hrms` (the app creates its collections in this database).
- `INITIAL_ADMIN_PASSWORD`: a unique password with at least 12 characters.
- `COOKIE_SECURE`: keep `false` for local HTTP development; set to `true` behind HTTPS in deployment.
- `MONGODB_MOCK`: `false` for Atlas. Tests set this to `true` automatically.

Do not commit `.env` or share its contents.

## 4. Create the collections and first Admin

With the virtual environment active and Atlas reachable:

```powershell
flask --app app init-db
```

This creates the MongoDB collections and unique indexes, seeds four departments, and creates the `admin` login with the password in `.env`. It creates that login only if one does not already exist. Changing `INITIAL_ADMIN_PASSWORD` later does not change an existing account's password. The command does not delete existing employee or admin records. The app does not import or use SQLite/MySQL data.

## 5. Run in VS Code

```powershell
flask --app app run --debug
```

Open the local address printed by Flask (normally `http://127.0.0.1:5000`) in a browser. Sign in through the **Admin** portal with username `admin` and the configured initial password. Create HR, Manager, and Employee accounts through **User accounts**; employee profiles can also be created with an optional linked portal account. Change the initial Admin password using a password manager and keep credentials private.

## 6. Deploy and diagnose on Render

This repository is a Flask application that renders its own pages from `templates/` and serves its own files from `static/`. The login form posts to the same site that served it. If you show this form on a separate Vercel domain, configure Vercel to proxy the app's page, login, and static-file requests to Render; this project does not contain a separate Vercel frontend or API client. Otherwise, open the Render web-service URL to use the Flask app.

In the Render web service, set the start command to `gunicorn app:app`. In **Environment**, check these variable names and values without sharing their contents:

- `SECRET_KEY`: a unique random value with at least 32 characters.
- `MONGODB_URI`: the Atlas `mongodb+srv://` connection string; URL-encode special characters in the database password.
- `MONGODB_DATABASE`: the exact database name that contains the HRMS records. This setting takes precedence over a database name in the URI.
- `MONGODB_MOCK`: `false`.
- `COOKIE_SECURE`: `true` for the HTTPS Render site.
- `FLASK_DEBUG`: do not set it to `1`.
- `INITIAL_ADMIN_PASSWORD`: needed only when running `init-db` to create the first Admin. It does not reset an existing Admin password.
- `HRMS_ADMIN_RESET_TOKEN`: leave unset except while using the temporary password-reset endpoint below.

In MongoDB Atlas, make sure the database user in `MONGODB_URI` can read and write the HRMS database and that Atlas Network Access allows connections from the Render service. Do not paste the URI or any secret into logs, chat, or source code.

### Temporary diagnostics when Render Shell is unavailable

Create a strong one-time token on your own computer:

```powershell
python -c "import secrets; print(secrets.token_urlsafe(32))"
```

In Render **Environment**, set `HRMS_DIAGNOSTIC_TOKEN` to that generated value and deploy. Do not put the token in source code or a URL. This endpoint is enabled only when the environment variable contains at least 32 ASCII characters.

In PowerShell, set `$serviceUrl` to your Render service URL and use a hidden prompt to send the token in the HTTP Authorization header:

```powershell
$serviceUrl = "https://YOUR-SERVICE.onrender.com"
$secureToken = Read-Host "Paste HRMS_DIAGNOSTIC_TOKEN" -AsSecureString
$tokenPointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secureToken)
try {
    $token = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($tokenPointer)
    Invoke-RestMethod -Method Get `
        -Uri "$serviceUrl/_temporary/auth-diagnostics" `
        -Headers @{ Authorization = "Bearer $token" }
}
finally {
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($tokenPointer)
    $secureToken.Dispose()
    Remove-Variable token -ErrorAction SilentlyContinue
}
```

On success, the JSON response reports the selected database, MongoDB ping status, whether the admin account exists, is active, and has the `Admin` role, plus the stored hash's algorithm family (`scrypt`, `pbkdf2`, or a safe status such as `invalid`). It never returns the hash itself or any credentials. If MongoDB fails, the endpoint returns HTTP 503 with a generic error code; it does not return exception details. A missing/short token configuration disables the endpoint (HTTP 404); a missing or incorrect Bearer token returns HTTP 401. Responses are marked `Cache-Control: no-store`.

The diagnostic endpoint is read-only. It cannot create an account, reset a password, or change any MongoDB record. It also does not verify a password. If the admin is missing, check that Render points to the intended database; do not initialize or modify production data as part of this diagnostic.

After a login attempt, Render logs include the password verification result and hash algorithm family, but never the username, submitted password, or hash. A `mismatch` result means that the username lookup found a record and the account was active with a matching portal before password verification ran.

After troubleshooting, first remove `HRMS_DIAGNOSTIC_TOKEN` from Render and deploy. The endpoint will then return 404. Next remove the temporary `temporary_auth_diagnostics` route from `app.py` and its endpoint tests from `tests/test_app.py`, then deploy again. Keep the route disabled until that removal is deployed. The diagnostic endpoint cannot reset a password.

### Temporary Admin password reset

Use this only after confirming that the existing `admin` account is the intended account. Generate a separate strong token locally:

```powershell
python -c "import secrets; print(secrets.token_urlsafe(32))"
```

Set that value as `HRMS_ADMIN_RESET_TOKEN` in Render and deploy. Do not commit or share it. The endpoint is disabled with HTTP 404 if the token is missing or too short.

Run this in a local PowerShell terminal. It prompts without echoing the token or new password and sends the password only in the HTTPS POST body:

```powershell
@'
import getpass
import json
import urllib.error
import urllib.request

base_url = input("Render HTTPS service URL: ").strip().rstrip("/")
if not base_url.lower().startswith("https://"):
    raise SystemExit("Use the HTTPS Render URL.")

token = getpass.getpass("HRMS_ADMIN_RESET_TOKEN: ")
password = getpass.getpass("New Admin password: ")
confirmation = getpass.getpass("Confirm new Admin password: ")
if len(password) < 12:
    raise SystemExit("The password must be at least 12 characters.")
if password != confirmation:
    raise SystemExit("The passwords do not match.")

request = urllib.request.Request(
    base_url + "/_temporary/admin-password-reset",
    data=json.dumps({"new_password": password}).encode("utf-8"),
    headers={
        "Authorization": "Bearer " + token,
        "Content-Type": "application/json",
    },
    method="POST",
)
try:
    with urllib.request.urlopen(request, timeout=30) as response:
        print(response.status)
        print(response.read().decode("utf-8"))
except urllib.error.HTTPError as error:
    print("Reset failed with HTTP", error.code)
    print(error.read().decode("utf-8"))
'@ | python -
```

The endpoint accepts only the existing username `admin`, requires its role to be `Admin`, and enforces a 12–128 character password. It uses `User.set_password()` and the custom MongoStore commit after clearing other documents tracked for the request. It never creates or deletes accounts, changes other users or employees, or returns/logs the new password or token. The endpoint requires HTTPS and a Bearer token, uses no-store response headers, and does not use the reset token from a URL.

After a successful reset, remove `HRMS_ADMIN_RESET_TOKEN` from Render and deploy; the endpoint will return 404. Then remove `ADMIN_RESET_ENDPOINT_PATH`, `_no_store_json`, `temporary_admin_password_reset`, `prevent_admin_reset_response_caching`, and the three reset tests from `app.py` and `tests/test_app.py`, and deploy again.

For a local code check, run the test suite with:

```powershell
python -m unittest discover -s tests -v
```

## 7. Available workflows

- **Dashboard:** workforce counts, attendance, leave queue, and authorized payroll overview.
- **Employee Exit Management:** Admin/HR can open three dedicated certificate pages for Experience, Employee Clearance, and Full & Final Settlement. Select an employee with a saved termination record to preview or download the PDF. Employee and exit dates are loaded from existing database records. Settlement inputs accept whole rupees only; gross is salary + leave encashment + other payments, and net is gross less deductions. Saving updates the termination record, recalculates the certificate, and returns generated documents to Draft for review. Paid settlements are locked. The six clearance sections (HR, Accounts, IT, Administration, Company Assets Return, and Pending Dues) save status, remarks, and authorised signatory names to `exit_clearance_items`; PDF signature lines are left blank for authorised wet signatures. This menu does not deactivate employees or alter the existing termination workflow.
- **Employees:** enter a company-assigned, unique Employee ID when creating or editing a profile, upload a profile image, create a linked login, view profiles and history, or deactivate an employee while preserving records.
- **Termination & exit certificates:** Admin/HR opens an employee profile and chooses **Terminate / deactivate**. The confirmed HR form captures the last working and relieving dates, reason, HR-approved settlement line items, payment details, and initial clearance statuses. Net settlement is calculated as salary + leave encashment + other earnings − deductions. The application does not guess salary proration or leave balances; HR must enter the approved amounts. Termination creates an audit record, deactivates the employee login, retains all existing HR history, and generates three private PDFs: **Full & Final Settlement**, **Experience**, and **Employee Clearance**. Admin/HR can preview, download individually, ZIP, regenerate, and update the four-part clearance checklist on the separate certificate page. Certificates remain marked **DRAFT** until all clearance items are verified and an authorised HR/Admin user approves them. Approval removes the DRAFT watermark. Employee/founder signatures and the company seal remain blank placeholders; use only authorized company assets.
- **Payroll:** create/update one salary per employee per month; net pay is calculated as earnings less deductions, PF, and professional tax. View/print a payslip or download a PDF.
- **Attendance:** authorized staff record or update a daily status, check-in/out, and inspect the month table/calendar.
- **Leave:** submit a request with an optional document. A linked manager reviews first; HR/Admin performs the final review. Requests without a manager are routed directly to HR. The request owner can see its status/history.
- **Reports:** employee, attendance, salary, leave, and department reports with CSV and Excel exports.
- **User accounts:** Admin creates HR/Manager/Employee logins and can deactivate/reactivate accounts. User passwords are stored as hashes.

## 8. Test the modules

These tests use `mongomock` and do not connect to Atlas:

```powershell
python -m unittest discover -s tests -v
```

Manual smoke-test checklist after signing in:

1. In **User accounts**, create an HR account and a Manager account linked to an employee profile.
2. In **Employees**, add a team member assigned to that manager, optionally create their Employee login, then edit their profile and view it.
3. In **Payroll**, save a salary and confirm the net amount; open the payslip, print it, and download the PDF.
4. In **Attendance**, save a status and check the monthly table and calendar.
5. Sign in as the linked employee, submit leave, sign in as Manager to approve, then sign in as HR to make the final decision.
6. In **Reports**, switch report types and download CSV and Excel exports.
7. Test termination on a disposable employee profile: submit HR-approved amounts, verify the three DRAFT certificate previews/downloads and ZIP, confirm approval is blocked while any clearance item is Pending, mark each item Cleared, then approve and confirm the watermark is removed. Confirm the employee login is disabled while salary, attendance, leave, and profile history remain.
8. Open **Employee Exit Management**, choose each certificate page, select a terminated employee, preview/download each PDF, then save clearance statuses, remarks, and authorised signatory names on the clearance page.
9. Sign in as Employee and confirm payroll pages and other employees' profiles are denied.

## Project layout

```text
FU-GLIDE-HRMS/
├── app.py
├── requirements.txt
├── requirements-dev.txt
├── mongo_store.py
├── README.md
├── templates/
│   ├── base.html
│   ├── exit_management.html
│   ├── exit_certificate.html
│   ├── login.html
│   ├── dashboard.html
│   ├── employees.html
│   ├── employee_form.html
│   ├── employee_profile.html
│   ├── termination_form.html
│   ├── termination_documents.html
│   ├── accounts.html
│   ├── salaries.html
│   ├── payslip.html
│   ├── attendance.html
│   ├── leaves.html
│   ├── reports.html
│   └── error.html
├── static/
│   ├── images/fuglide-logo.jpeg
│   ├── css/style.css
│   └── js/app.js
└── tests/test_app.py
```

MongoEngine creates the HRMS collections and indexes when initializing the Atlas database. The app intentionally has no SQLite or MySQL fallback.

## 9. Production deployment notes

This is a functional starter, not a production deployment by itself. Before using real employee data, deploy behind HTTPS, set `COOKIE_SECURE=true`, configure a strong secret key and database credentials, turn off Flask debug mode, back up the database, and configure encrypted storage/backups and access monitoring for personal/bank data. Uploaded documents and images are stored on the app server in `uploads/`; termination PDFs are under the non-static `uploads/termination-documents/` directory and are served only through authenticated routes. Use private persistent storage and retention controls for deployment. The settlement form intentionally requires HR-approved figures because the existing schema has no approved leave balance or configured salary proration policy. Database migrations, password reset/MFA, configurable leave balances/holiday calendars, audit exports, and organization-specific payroll/legal rules need to be added for your policies.

# FU-GLIDE-HRMS
