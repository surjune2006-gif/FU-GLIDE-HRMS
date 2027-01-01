import unittest
from decimal import Decimal
from datetime import date, timedelta
from io import BytesIO
import os
import tempfile
import zipfile
from unittest.mock import Mock, patch

from openpyxl import load_workbook
from pymongo.errors import PyMongoError

os.environ["MONGODB_URI"] = "mongodb://localhost/fuglide_hrms_test"
os.environ["MONGODB_DATABASE"] = "fuglide_hrms_test"
os.environ["MONGODB_MOCK"] = "true"
os.environ["SECRET_KEY"] = "test-only-secret-key-not-for-production"
import app as app_module
from app import (
    Attendance, Department, Employee, EmployeeClearance, ExitClearanceItem,
    LeaveApproval, LeaveRequest, Salary,
    TerminationAudit, TerminationDocument, TerminationRecord, User, app, db,
)


class HrmsRouteTests(unittest.TestCase):
    def setUp(self):
        self.termination_folder = tempfile.TemporaryDirectory()
        app.config.update(
            TESTING=True,
            WTF_CSRF_ENABLED=False,
            MONGODB_DATABASE="fuglide_hrms_test",
            MONGODB_MOCK=True,
            UPLOAD_FOLDER="test-uploads",
            TERMINATION_FOLDER=self.termination_folder.name,
        )
        self.client = app.test_client()
        with app.app_context():
            db.drop_all()
            db.create_all()
            department = Department(name="Engineering")
            db.session.add(department)
            manager = Employee(
                employee_code="FG-MGR-1", full_name="Morgan Manager",
                email="morgan@example.test", department=department,
            )
            member = Employee(
                employee_code="FG-EMP-1", full_name="Taylor Employee",
                email="taylor@example.test", department=department, manager=manager,
            )
            db.session.add_all([manager, member])
            db.session.flush()
            users = [
                User(username="admin", role="Admin"),
                User(username="hr", role="HR"),
                User(username="manager", role="Manager", employee_id=manager.id),
                User(username="employee", role="Employee", employee_id=member.id),
            ]
            for user in users:
                user.set_password("test-password-123")
            db.session.add_all(users)
            db.session.commit()
            self.manager_id = manager.id
            self.member_id = member.id

    def tearDown(self):
        with app.app_context():
            db.session.remove()
            db.drop_all()
        self.termination_folder.cleanup()

    def sign_in(self, username, role):
        return self.client.post("/login", data={
            "username": username,
            "password": "test-password-123",
            "role": role,
        }, follow_redirects=True)

    def sign_out(self):
        self.client.post("/logout")

    def test_login_requires_the_matching_portal(self):
        response = self.client.post("/login", data={
            "username": "admin", "password": "test-password-123", "role": "HR",
        }, follow_redirects=True)
        self.assertIn(b"incorrect", response.data)
        self.assertEqual(self.client.get("/").status_code, 302)

    def test_login_diagnostics_do_not_log_credentials(self):
        with app.app_context():
            stored_hash = User.query.filter_by(username="admin").one().password_hash
            hash_algorithm = app_module._password_hash_algorithm(stored_hash)
        cases = [
            (
                {"username": "admin", "password": "wrong-password", "role": "Admin"},
                "password_mismatch",
            ),
            (
                {"username": "missing-user", "password": "test-password-123", "role": "Admin"},
                "user_not_found",
            ),
            (
                {"username": "admin", "password": "test-password-123", "role": "HR"},
                "portal_mismatch",
            ),
        ]
        for form_data, reason in cases:
            with self.subTest(reason=reason), self.assertLogs("app", level="INFO") as logs:
                response = self.client.post("/login", data=form_data)
            self.assertIn(b"incorrect", response.data)
            log_output = "\n".join(logs.output)
            self.assertIn(f"reason={reason}", log_output)
            self.assertNotIn(form_data["username"], log_output)
            self.assertNotIn(form_data["password"], log_output)
            self.assertNotIn(stored_hash, log_output)
            if reason == "password_mismatch":
                self.assertIn(
                    "Password verification completed "
                    f"(result=mismatch, algorithm={hash_algorithm}).",
                    log_output,
                )

    def test_check_admin_reports_database_and_account_health(self):
        result = app.test_cli_runner().invoke(args=["check-admin"])
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertIn("MongoDB ping succeeded.", result.output)
        self.assertIn("Selected database: fuglide_hrms_test", result.output)
        self.assertIn("Role is Admin: True", result.output)
        self.assertIn("Account is active: True", result.output)
        self.assertIn("Password hash is present: True", result.output)
        self.assertNotIn("test-password-123", result.output)

    def test_auth_diagnostics_rejects_missing_and_query_parameter_tokens(self):
        token = "a-strong-temporary-diagnostic-token-123456"
        path = "/_temporary/auth-diagnostics"
        with patch.dict(os.environ, {"HRMS_DIAGNOSTIC_TOKEN": token}):
            with patch.object(app_module, "get_db") as get_database:
                missing = self.client.get(path)
                query_token = self.client.get(f"{path}?token={token}")
                wrong = self.client.get(
                    path,
                    headers={"Authorization": "Bearer incorrect-token"},
                )
        with patch.dict(os.environ, {"HRMS_DIAGNOSTIC_TOKEN": ""}):
            disabled = self.client.get(path)

        for response in (missing, query_token, wrong):
            self.assertEqual(response.status_code, 401)
            self.assertEqual(response.get_json(), {"error": "unauthorized"})
            self.assertEqual(response.headers["Cache-Control"], "no-store")
        self.assertEqual(disabled.status_code, 404)
        self.assertEqual(disabled.headers["Cache-Control"], "no-store")
        get_database.assert_not_called()

    def test_auth_diagnostics_reports_only_safe_admin_and_database_status(self):
        token = "a-strong-temporary-diagnostic-token-123456"
        with app.app_context():
            stored_hash = User.query.filter_by(username="admin").one().password_hash
            expected_hash_algorithm = app_module._password_hash_algorithm(stored_hash)
        with patch.dict(os.environ, {"HRMS_DIAGNOSTIC_TOKEN": token}):
            response = self.client.get(
                "/_temporary/auth-diagnostics",
                headers={"Authorization": f"Bearer {token}"},
            )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.headers["Cache-Control"], "no-store")
        self.assertEqual(response.get_json(), {
            "status": "ok",
            "database": "fuglide_hrms_test",
            "mongo_connected": True,
            "admin_exists": True,
            "admin_active": True,
            "admin_role_is_admin": True,
            "admin_password_hash_algorithm": expected_hash_algorithm,
        })
        self.assertNotIn(stored_hash.encode(), response.data)
        self.assertNotIn(token.encode(), response.data)

    def test_auth_diagnostics_hides_database_error_details(self):
        token = "a-strong-temporary-diagnostic-token-123456"
        database = Mock()
        database.name = "fuglide_hrms_test"
        database.command.side_effect = PyMongoError("sensitive connection details")
        with patch.dict(os.environ, {"HRMS_DIAGNOSTIC_TOKEN": token}):
            with patch.object(app_module, "get_db", return_value=database):
                response = self.client.get(
                    "/_temporary/auth-diagnostics",
                    headers={"Authorization": f"Bearer {token}"},
                )

        self.assertEqual(response.status_code, 503)
        self.assertEqual(response.headers["Cache-Control"], "no-store")
        self.assertEqual(response.get_json(), {
            "status": "error",
            "database": "fuglide_hrms_test",
            "mongo_connected": False,
            "error": "database_unavailable",
        })
        self.assertNotIn(b"sensitive connection details", response.data)

    def test_temporary_password_reset_changes_only_existing_admin(self):
        token = "a-strong-temporary-admin-reset-token-123456"
        new_password = "new-admin-password-2027"
        with app.app_context():
            admin_id = User.query.filter_by(username="admin").one().id
            employee_count = Employee.query.count()
            member_name = db.session.get(Employee, self.member_id).full_name

        signed_in = self.client.post(
            "/login",
            base_url="https://localhost",
            data={
                "username": "hr",
                "password": "test-password-123",
                "role": "HR",
            },
            follow_redirects=True,
        )
        self.assertEqual(signed_in.status_code, 200)

        app.config["WTF_CSRF_ENABLED"] = True
        try:
            with patch.dict(os.environ, {"HRMS_ADMIN_RESET_TOKEN": token}):
                response = self.client.post(
                    "/_temporary/admin-password-reset",
                    base_url="https://localhost",
                    headers={"Authorization": f"Bearer {token}"},
                    json={"new_password": new_password},
                )
        finally:
            app.config["WTF_CSRF_ENABLED"] = False

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.headers["Cache-Control"], "no-store")
        self.assertEqual(response.get_json(), {
            "status": "ok",
            "message": "Admin password updated.",
        })
        self.assertNotIn(new_password.encode(), response.data)
        self.assertNotIn(token.encode(), response.data)
        with app.app_context():
            admin = User.query.filter_by(username="admin").one()
            hr = User.query.filter_by(username="hr").one()
            self.assertEqual(admin.id, admin_id)
            self.assertTrue(admin.check_password(new_password))
            self.assertFalse(admin.check_password("test-password-123"))
            self.assertTrue(hr.check_password("test-password-123"))
            self.assertEqual(User.query.count(), 4)
            self.assertEqual(Employee.query.count(), employee_count)
            self.assertEqual(
                db.session.get(Employee, self.member_id).full_name,
                member_name,
            )

    def test_temporary_password_reset_requires_https_bearer_and_valid_body(self):
        token = "a-strong-temporary-admin-reset-token-123456"
        path = "/_temporary/admin-password-reset"
        with patch.dict(os.environ, {"HRMS_ADMIN_RESET_TOKEN": token}):
            http_response = self.client.post(
                path,
                base_url="http://localhost",
                headers={"Authorization": f"Bearer {token}"},
                json={"new_password": "a-valid-long-password"},
            )
            missing_header = self.client.post(
                path,
                base_url="https://localhost",
                json={"new_password": "a-valid-long-password"},
            )
            forwarded_https = self.client.post(
                path,
                base_url="http://localhost",
                headers={"X-Forwarded-Proto": "https"},
                json={"new_password": "a-valid-long-password"},
            )
            query_token = self.client.post(
                f"{path}?token={token}",
                base_url="https://localhost",
                json={"new_password": "a-valid-long-password"},
            )
            username_in_body = self.client.post(
                path,
                base_url="https://localhost",
                headers={"Authorization": f"Bearer {token}"},
                json={"username": "hr", "new_password": "a-valid-long-password"},
            )
            short_password = self.client.post(
                path,
                base_url="https://localhost",
                headers={"Authorization": f"Bearer {token}"},
                json={"new_password": "too-short"},
            )
        with patch.dict(os.environ, {"HRMS_ADMIN_RESET_TOKEN": ""}):
            disabled = self.client.post(
                path,
                base_url="https://localhost",
                headers={"Authorization": f"Bearer {token}"},
                json={"new_password": "a-valid-long-password"},
            )
        wrong_method = self.client.get(path, base_url="https://localhost")

        self.assertEqual(http_response.get_json(), {"error": "https_required"})
        self.assertEqual(missing_header.get_json(), {"error": "unauthorized"})
        self.assertEqual(forwarded_https.get_json(), {"error": "unauthorized"})
        self.assertEqual(query_token.get_json(), {"error": "unauthorized"})
        self.assertEqual(username_in_body.get_json(), {"error": "invalid_request"})
        self.assertEqual(short_password.get_json(), {
            "error": "password_length_invalid",
            "minimum_length": 12,
        })
        self.assertEqual(disabled.status_code, 404)
        self.assertEqual(wrong_method.status_code, 405)
        for response in (
            http_response, missing_header, forwarded_https, query_token,
            username_in_body, short_password, disabled, wrong_method,
        ):
            self.assertEqual(response.headers["Cache-Control"], "no-store")
        with app.app_context():
            self.assertTrue(
                User.query.filter_by(username="admin").one().check_password(
                    "test-password-123"
                )
            )

    def test_temporary_password_reset_hides_persistence_errors(self):
        token = "a-strong-temporary-admin-reset-token-123456"
        with patch.dict(os.environ, {"HRMS_ADMIN_RESET_TOKEN": token}):
            with patch.object(
                db.session,
                "commit",
                side_effect=PyMongoError("sensitive database details"),
            ):
                response = self.client.post(
                    "/_temporary/admin-password-reset",
                    base_url="https://localhost",
                    headers={"Authorization": f"Bearer {token}"},
                    json={"new_password": "new-admin-password-2027"},
                )

        self.assertEqual(response.status_code, 503)
        self.assertEqual(response.headers["Cache-Control"], "no-store")
        self.assertEqual(response.get_json(), {"error": "database_unavailable"})
        self.assertNotIn(b"sensitive database details", response.data)
        with app.app_context():
            self.assertTrue(
                User.query.filter_by(username="admin").one().check_password(
                    "test-password-123"
                )
            )

    def test_admin_password_reset_uses_hidden_prompt_and_preserves_account(self):
        new_password = "new-admin-password-2027"
        result = app.test_cli_runner().invoke(
            args=["reset-admin-password"],
            input=f"{new_password}\n{new_password}\n",
        )
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertIn("Admin password updated.", result.output)
        self.assertNotIn(new_password, result.output)
        with app.app_context():
            admin = User.query.filter_by(username="admin").one()
            self.assertEqual(admin.role, "Admin")
            self.assertTrue(admin.active)
            self.assertTrue(admin.check_password(new_password))

    def test_changing_credentials_replaces_old_login_and_ends_session(self):
        self.sign_in("admin", "Admin")
        response = self.client.post("/account/settings", data={
            "new_username": "new-admin",
            "new_password": "new-admin-password-2026",
            "confirm_password": "new-admin-password-2026",
        }, follow_redirects=True)
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Sign in with your new username", response.data)
        self.assertEqual(self.client.get("/").status_code, 302)
        with app.app_context():
            self.assertIsNone(User.query.filter_by(username="admin").first())
            user = User.query.filter_by(username="new-admin").one()
            self.assertTrue(user.check_password("new-admin-password-2026"))
        old_login = self.client.post("/login", data={
            "username": "admin", "password": "test-password-123", "role": "Admin",
        }, follow_redirects=True)
        self.assertIn(b"incorrect", old_login.data)
        new_login = self.client.post("/login", data={
            "username": "new-admin", "password": "new-admin-password-2026",
            "role": "Admin",
        }, follow_redirects=True)
        self.assertIn(b"Good", new_login.data)

    def test_employee_cannot_open_payroll_or_another_profile(self):
        with app.app_context():
            own_salary = Salary(
                employee_id=self.member_id, month="2026-12", basic=Decimal("1000"),
                net_salary=Decimal("1000"), payment_status="Pending",
            )
            private_salary = Salary(
                employee_id=self.manager_id, month="2026-12", basic=Decimal("2000"),
                net_salary=Decimal("2000"), payment_status="Pending",
            )
            db.session.add_all([own_salary, private_salary])
            db.session.commit()
            own_salary_id = own_salary.id
            private_salary_id = private_salary.id
        self.sign_in("employee", "Employee")
        self.assertEqual(self.client.get("/salaries").status_code, 403)
        self.assertEqual(self.client.get(f"/employees/{self.manager_id}").status_code, 403)
        self.assertEqual(self.client.get(f"/employees/{self.member_id}").status_code, 200)
        self.assertEqual(self.client.get(f"/payslips/{own_salary_id}").status_code, 200)
        self.assertEqual(self.client.get(f"/payslips/{private_salary_id}").status_code, 403)

    def test_salary_is_calculated_and_pdf_is_generated(self):
        self.sign_in("admin", "Admin")
        response = self.client.post("/salaries", data={
            "employee_id": str(self.member_id), "month": "2026-12",
            "basic": "50000", "hra": "10000", "allowances": "3000",
            "bonuses": "2000", "deductions": "1000", "pf": "1800",
            "professional_tax": "200", "payment_status": "Paid",
            "payment_date": "2026-12-31",
        }, follow_redirects=True)
        self.assertEqual(response.status_code, 200)
        with app.app_context():
            salary = Salary.query.one()
            self.assertEqual(salary.net_salary, Decimal("62000.00"))
            salary_id = salary.id
        pdf = self.client.get(f"/payslips/{salary_id}/pdf")
        self.assertEqual(pdf.status_code, 200)
        self.assertEqual(pdf.mimetype, "application/pdf")
        self.assertTrue(pdf.data.startswith(b"%PDF"))

    def test_employee_registration_creates_profile_and_employee_login(self):
        self.sign_in("admin", "Admin")
        with app.app_context():
            department_id = Department.query.one().id
        response = self.client.post("/employees/new", data={
            "employee_code": "CASEY-100", "full_name": "Casey Newhire",
            "email": "casey@example.test",
            "mobile": "555-0101", "department_id": str(department_id),
            "designation": "Designer", "employment_type": "Full-time",
            "joining_date": "2026-12-01", "username": "casey",
            "password": "casey-initial-password", "account_role": "Employee",
        }, follow_redirects=True)
        self.assertEqual(response.status_code, 200)
        with app.app_context():
            employee = Employee.query.filter_by(email="casey@example.test").one()
            user = User.query.filter_by(username="casey").one()
            self.assertEqual(employee.employee_code, "CASEY-100")
            self.assertEqual(user.employee_id, employee.id)
            self.assertEqual(user.role, "Employee")
            employee_id = employee.id
        edited = self.client.post(f"/employees/{employee_id}/edit", data={
            "employee_code": "CASEY-101", "full_name": "Casey Newhire",
            "email": "casey@example.test", "designation": "Designer",
            "employment_type": "Full-time",
        }, follow_redirects=True)
        self.assertEqual(edited.status_code, 200)
        with app.app_context():
            employee = db.session.get(Employee, employee_id)
            self.assertEqual(employee.employee_code, "CASEY-101")
            self.assertEqual(Employee.query.count(), 3)
        self.assertIn(b"CASEY-100", response.data)
        self.sign_out()
        portal = self.client.post("/login", data={
            "username": "casey", "password": "casey-initial-password",
            "role": "Employee",
        }, follow_redirects=True)
        self.assertEqual(portal.status_code, 200)
        self.assertIn(b"Casey Newhire", portal.data)

    def test_leave_requires_manager_then_hr_approval(self):
        self.sign_in("employee", "Employee")
        response = self.client.post("/leaves", data={
            "leave_type": "Casual Leave", "start_date": "2026-12-24",
            "end_date": "2026-12-25", "reason": "Personal time",
        }, follow_redirects=True)
        self.assertEqual(response.status_code, 200)
        with app.app_context():
            leave = LeaveRequest.query.one()
            self.assertEqual(leave.days, 2)
            leave_id = leave.id

        self.sign_out()
        self.sign_in("manager", "Manager")
        self.client.post(f"/leaves/{leave_id}/decision", data={
            "decision": "Approved", "comment": "Manager approved",
        })
        with app.app_context():
            self.assertEqual(db.session.get(LeaveRequest, leave_id).status, "Pending HR")

        self.sign_out()
        self.sign_in("hr", "HR")
        self.client.post(f"/leaves/{leave_id}/decision", data={
            "decision": "Approved", "comment": "HR approved",
        })
        with app.app_context():
            leave = db.session.get(LeaveRequest, leave_id)
            self.assertEqual(leave.status, "Approved")
            self.assertEqual(LeaveApproval.query.filter_by(leave_request_id=leave_id).count(), 2)

    def test_attendance_and_export_routes(self):
        self.sign_in("hr", "HR")
        response = self.client.post("/attendance", data={
            "employee_id": str(self.member_id), "work_date": "2026-12-21",
            "status": "Work From Home", "check_in": "09:00", "check_out": "17:00",
        }, follow_redirects=True)
        self.assertEqual(response.status_code, 200)
        with app.app_context():
            self.assertEqual(Attendance.query.one().status, "Work From Home")
        exported = self.client.get("/reports/export/employees/xlsx")
        self.assertEqual(exported.status_code, 200)
        self.assertEqual(exported.mimetype, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    def test_spreadsheet_exports_escape_formula_like_employee_values(self):
        self.sign_in("hr", "HR")
        with app.app_context():
            employee = db.session.get(Employee, self.member_id)
            employee.full_name = "=1+1"
            db.session.commit()
        csv_export = self.client.get("/reports/export/employees/csv")
        self.assertIn(b"'=1+1", csv_export.data)
        excel_export = self.client.get("/reports/export/employees/xlsx")
        workbook = load_workbook(BytesIO(excel_export.data), data_only=False)
        matching = [cell for cell in workbook.active["B"] if cell.value == "'=1+1"]
        self.assertEqual(len(matching), 1)
        self.assertNotEqual(matching[0].data_type, "f")

    def test_admin_pages_render(self):
        self.sign_in("admin", "Admin")
        logo = self.client.get("/static/images/fuglide-logo.jpeg")
        self.assertEqual(logo.status_code, 200)
        self.assertEqual(logo.mimetype, "image/jpeg")
        logo.close()
        with app.app_context():
            employee = db.session.get(Employee, self.member_id)
            salary = Salary(
                employee_id=employee.id, month="2026-12", basic=Decimal("1000"),
                net_salary=Decimal("1000"), payment_status="Pending",
            )
            db.session.add(salary)
            db.session.commit()
            employee_id = employee.id
            salary_id = salary.id
        urls = [
            "/", "/employees", "/employees/new", f"/employees/{employee_id}",
            "/accounts", "/account/settings", "/salaries", f"/payslips/{salary_id}", "/attendance",
            "/leaves", "/reports", "/reports?type=departments",
        ]
        for path in urls:
            with self.subTest(path=path):
                response = self.client.get(path)
                self.assertEqual(response.status_code, 200, response.get_data(as_text=True)[:500])

    def test_only_hr_and_admin_can_start_termination(self):
        self.sign_in("employee", "Employee")
        self.assertEqual(self.client.get(f"/employees/{self.member_id}/terminate").status_code, 403)
        self.assertEqual(self.client.post(f"/employees/{self.member_id}/terminate").status_code, 403)
        self.sign_out()
        self.sign_in("manager", "Manager")
        self.assertEqual(self.client.get(f"/employees/{self.member_id}/terminate").status_code, 403)
        with app.app_context():
            self.assertTrue(db.session.get(Employee, self.member_id).active)
            self.assertEqual(TerminationRecord.query.count(), 0)

    def test_future_joining_date_blocks_exit_form_with_clear_message(self):
        self.sign_in("hr", "HR")
        with app.app_context():
            employee = db.session.get(Employee, self.member_id)
            employee.joining_date = date.today() + timedelta(days=1)
            db.session.commit()

        response = self.client.get(
            f"/employees/{self.member_id}/terminate",
            follow_redirects=True,
        )
        self.assertEqual(response.status_code, 200)
        self.assertIn(
            b"Exit details cannot be entered because the employee&#39;s joining date is in the future.",
            response.data,
        )
        with app.app_context():
            employee = db.session.get(Employee, self.member_id)
            self.assertTrue(employee.active)
            self.assertEqual(TerminationRecord.query.count(), 0)

    def test_exit_management_pages_generate_pdfs_and_save_clearance(self):
        self.sign_in("hr", "HR")
        with app.app_context():
            admin = User.query.filter_by(username="admin").one()
            termination = TerminationRecord(
                employee_id=self.member_id,
                termination_reason="Employment ended",
                last_working_date=date.today(),
                date_of_relieving=date.today(),
                last_month_salary=Decimal("2500.00"),
                leave_encashment=Decimal("100.00"),
                other_earnings=Decimal("50.00"),
                deductions=Decimal("25.00"),
                settlement_amount=Decimal("2625.00"),
                reference_number="FG/HR/FNF/TEST/EXIT-1",
                terminated_by_user_id=admin.id,
                document_generation_status="Draft",
            )
            db.session.add(termination)
            db.session.commit()

        dashboard = self.client.get("/exit-management")
        self.assertEqual(dashboard.status_code, 200)
        self.assertIn(b"Experience Certificate", dashboard.data)
        self.assertIn(b"Employee Clearance Certificate", dashboard.data)
        self.assertIn(b"Full &amp; Final Settlement Certificate", dashboard.data)

        pages = {
            "experience": "/exit-management/experience",
            "clearance": "/exit-management/clearance",
            "settlement": "/exit-management/settlement",
        }
        for certificate_type, path in pages.items():
            response = self.client.get(f"{path}?employee_id={self.member_id}")
            self.assertEqual(response.status_code, 200)
            self.assertIn(b"Taylor Employee", response.data)
            preview = self.client.get(
                f"/exit-management/{certificate_type}/{self.member_id}/preview"
            )
            self.assertEqual(preview.status_code, 200)
            self.assertEqual(preview.mimetype, "application/pdf")
            self.assertTrue(preview.data.startswith(b"%PDF"))
            preview.close()
            downloaded = self.client.get(
                f"/exit-management/{certificate_type}/{self.member_id}/download"
            )
            self.assertEqual(downloaded.status_code, 200)
            self.assertEqual(downloaded.mimetype, "application/pdf")
            self.assertIn("attachment", downloaded.headers["Content-Disposition"])
            downloaded.close()

        clearance_data = {"employee_id": str(self.member_id)}
        for section_key, _ in (
            ("hr", "HR Department"),
            ("accounts", "Accounts Department"),
            ("it", "IT Department"),
            ("administration", "Administration Department"),
            ("company_assets", "Company Assets Return"),
            ("pending_dues", "Pending Dues"),
        ):
            clearance_data[f"{section_key}_status"] = "Cleared"
            clearance_data[f"{section_key}_remarks"] = "Verified"
            clearance_data[f"{section_key}_signatory"] = f"{section_key.title()} Lead"
        saved = self.client.post(
            "/exit-management/clearance", data=clearance_data,
            follow_redirects=True,
        )
        self.assertEqual(saved.status_code, 200)
        self.assertIn(b"Employee clearance details saved.", saved.data)
        with app.app_context():
            items = ExitClearanceItem.query.order_by(ExitClearanceItem.section_key).all()
            self.assertEqual(len(items), 6)
            self.assertTrue(all(item.status == "Cleared" for item in items))
            self.assertTrue(all(item.remarks == "Verified" for item in items))
            self.assertTrue(all(item.authorized_signatory for item in items))
            self.assertTrue(db.session.get(Employee, self.member_id).active)

        self.sign_out()
        self.sign_in("manager", "Manager")
        self.assertEqual(self.client.get("/exit-management").status_code, 403)
        self.assertEqual(
            self.client.get(
                f"/exit-management/experience/{self.member_id}/preview"
            ).status_code,
            403,
        )

    def test_settlement_page_rejects_fractions_and_saves_whole_rupee_calculation(self):
        self.sign_in("hr", "HR")
        with app.app_context():
            admin = User.query.filter_by(username="admin").one()
            termination = TerminationRecord(
                employee_id=self.member_id,
                termination_reason="Employment ended",
                last_working_date=date.today(),
                date_of_relieving=date.today(),
                last_month_salary=Decimal("1000.00"),
                leave_encashment=Decimal("200.00"),
                other_earnings=Decimal("50.00"),
                deductions=Decimal("25.00"),
                settlement_amount=Decimal("1225.00"),
                reference_number="FG/HR/FNF/TEST/INTEGER-1",
                terminated_by_user_id=admin.id,
                document_generation_status="Approved",
            )
            db.session.add(termination)
            db.session.commit()

        page = self.client.get(
            f"/exit-management/settlement?employee_id={self.member_id}"
        )
        self.assertEqual(page.status_code, 200)
        self.assertIn(b'step="1"', page.data)
        self.assertIn(b"Gross amount", page.data)
        self.assertIn(b"Net settlement", page.data)

        invalid = self.client.post(
            "/exit-management/settlement",
            data={
                "employee_id": str(self.member_id),
                "last_month_salary": "1000",
                "leave_encashment": "200",
                "other_earnings": "50.25",
                "settlement_deductions": "25",
            },
            follow_redirects=True,
        )
        self.assertEqual(invalid.status_code, 200)
        self.assertIn(b"Other Earnings must be entered as a whole rupee amount.", invalid.data)
        with app.app_context():
            termination = TerminationRecord.query.one()
            self.assertEqual(termination.other_earnings, Decimal("50.00"))
            self.assertEqual(termination.settlement_amount, Decimal("1225.00"))
            self.assertEqual(termination.document_generation_status, "Approved")

        saved = self.client.post(
            "/exit-management/settlement",
            data={
                "employee_id": str(self.member_id),
                "last_month_salary": "1000",
                "leave_encashment": "200",
                "other_earnings": "50",
                "settlement_deductions": "150",
            },
            follow_redirects=True,
        )
        self.assertEqual(saved.status_code, 200)
        self.assertIn(b"Gross and net amounts were recalculated", saved.data)
        with app.app_context():
            termination = TerminationRecord.query.one()
            self.assertEqual(termination.settlement_amount, Decimal("1100.00"))
            self.assertEqual(termination.document_generation_status, "Draft")
            audit = TerminationAudit.query.filter_by(
                termination_id=termination.id, action="settlement_updated",
            ).one()
            self.assertIn("whole-rupee", audit.details)

    def test_termination_generates_private_draft_pdfs_audit_and_zip(self):
        self.sign_in("hr", "HR")
        exit_date = date.today().isoformat()
        with app.app_context():
            db.session.add_all([
                Salary(
                    employee_id=self.member_id, month=date.today().strftime("%Y-%m"),
                    basic=Decimal("1000"), net_salary=Decimal("1000"),
                    payment_status="Pending",
                ),
                Attendance(
                    employee_id=self.member_id, work_date=date.today(), status="Present",
                ),
                LeaveRequest(
                    employee_id=self.member_id, leave_type="Casual Leave",
                    start_date=date.today(), end_date=date.today(), days=1,
                    reason="Personal leave",
                ),
            ])
            db.session.commit()
        form_data = {
            "confirm_termination": "yes",
            "termination_reason": "End of employment",
            "last_working_date": exit_date,
            "date_of_relieving": exit_date,
            "last_month_salary": "2000",
            "leave_encashment": "300",
            "other_earnings": "100",
            "settlement_deductions": "150",
            "payment_status": "Pending",
            "payment_mode": "",
            "payment_date": "",
        }
        response = self.client.post(
            f"/employees/{self.member_id}/terminate", data=form_data,
            follow_redirects=True,
        )
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Termination &amp; Exit Documents", response.data)
        with app.app_context():
            employee = db.session.get(Employee, self.member_id)
            termination = TerminationRecord.query.one()
            documents = TerminationDocument.query.order_by(TerminationDocument.document_type).all()
            self.assertFalse(employee.active)
            self.assertFalse(User.query.filter_by(username="employee").one().active)
            self.assertEqual(Salary.query.filter_by(employee_id=self.member_id).count(), 1)
            self.assertEqual(Attendance.query.filter_by(employee_id=self.member_id).count(), 1)
            self.assertEqual(LeaveRequest.query.filter_by(employee_id=self.member_id).count(), 1)
            self.assertEqual(termination.settlement_amount, Decimal("2250.00"))
            self.assertEqual(termination.document_generation_status, "Draft")
            self.assertEqual(len(documents), 3)
            self.assertEqual(TerminationAudit.query.filter_by(termination_id=termination.id).count(), 2)
            self.assertTrue(all(document.status == "Draft" for document in documents))
            self.assertTrue(all(os.path.isfile(os.path.join(self.termination_folder.name, document.file_path)) for document in documents))
            self.assertTrue(all("static" not in document.file_path for document in documents))
            document_id = documents[0].id
            termination_id = termination.id

        certificate_page = self.client.get(
            f"/employees/{self.member_id}/termination-documents"
        )
        self.assertEqual(certificate_page.status_code, 200)
        self.assertIn(b"Termination &amp; Exit Certificates", certificate_page.data)
        self.assertIn(b"Full &amp; Final Settlement Certificate", certificate_page.data)
        self.assertIn(b"Experience Certificate", certificate_page.data)
        self.assertIn(b"Employee Clearance Certificate", certificate_page.data)
        self.assertEqual(certificate_page.data.count(b"<iframe"), 3)

        preview = self.client.get(f"/termination-documents/{document_id}/preview")
        self.assertEqual(preview.status_code, 200)
        self.assertEqual(preview.mimetype, "application/pdf")
        self.assertTrue(preview.data.startswith(b"%PDF"))
        preview.close()
        downloaded = self.client.get(f"/termination-documents/{document_id}/download")
        self.assertEqual(downloaded.status_code, 200)
        downloaded.close()
        archive_response = self.client.get(
            f"/employees/{self.member_id}/termination-documents.zip"
        )
        self.assertEqual(archive_response.status_code, 200)
        with zipfile.ZipFile(BytesIO(archive_response.data)) as archive:
            self.assertEqual(len(archive.namelist()), 3)
            self.assertTrue(all(name.endswith(".pdf") for name in archive.namelist()))
        archive_response.close()

        self.sign_out()
        self.sign_in("manager", "Manager")
        self.assertEqual(
            self.client.get(f"/termination-documents/{document_id}/preview").status_code,
            403,
        )
        self.assertEqual(
            self.client.get(
                f"/employees/{self.member_id}/termination-documents"
            ).status_code,
            403,
        )
        self.assertEqual(
            self.client.post(f"/terminations/{termination_id}/approve").status_code,
            403,
        )

    def test_invalid_settlement_does_not_deactivate_employee_or_create_documents(self):
        self.sign_in("hr", "HR")
        exit_date = date.today().isoformat()
        response = self.client.post(
            f"/employees/{self.member_id}/terminate",
            data={
                "confirm_termination": "yes",
                "termination_reason": "End of employment",
                "last_working_date": exit_date,
                "date_of_relieving": exit_date,
                "last_month_salary": "100",
                "leave_encashment": "0",
                "other_earnings": "0",
                "settlement_deductions": "101",
                "payment_status": "Pending",
            },
        )
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Settlement deductions cannot exceed gross amount payable", response.data)
        with app.app_context():
            self.assertTrue(db.session.get(Employee, self.member_id).active)
            self.assertEqual(TerminationRecord.query.count(), 0)
            self.assertEqual(TerminationDocument.query.count(), 0)
        self.assertEqual(os.listdir(self.termination_folder.name), [])

    def test_hr_can_approve_and_regenerate_termination_documents(self):
        self.sign_in("admin", "Admin")
        exit_date = date.today().isoformat()
        response = self.client.post(
            f"/employees/{self.member_id}/terminate",
            data={
                "confirm_termination": "yes",
                "termination_reason": "Role ended",
                "last_working_date": exit_date,
                "date_of_relieving": exit_date,
                "last_month_salary": "0",
                "leave_encashment": "0",
                "other_earnings": "0",
                "settlement_deductions": "0",
                "payment_status": "Pending",
            },
        )
        self.assertEqual(response.status_code, 302)
        with app.app_context():
            termination = TerminationRecord.query.one()
            termination_id = termination.id
            self.assertEqual(
                {document.document_type for document in termination.documents},
                {"settlement", "experience", "clearance"},
            )
            self.assertFalse(all(
                getattr(termination.clearance, field) == "Cleared"
                for field in ("department_status", "assets_status", "finance_status", "hr_status")
            ))
        blocked_approval = self.client.post(
            f"/terminations/{termination_id}/approve", follow_redirects=True
        )
        self.assertIn(b"All employee clearance items must be marked Cleared", blocked_approval.data)
        clearance_response = self.client.post(
            f"/terminations/{termination_id}/clearance",
            data={
                "department_status": "Cleared",
                "assets_status": "Cleared",
                "finance_status": "Cleared",
                "hr_status": "Cleared",
                "notes": "Verified with department owners",
                "confirm_clearances": "yes",
            },
            follow_redirects=True,
        )
        self.assertEqual(clearance_response.status_code, 200)
        with app.app_context():
            clearance = EmployeeClearance.query.one()
            self.assertEqual(clearance.notes, "Verified with department owners")
            self.assertTrue(all(
                getattr(clearance, field) == "Cleared"
                for field in ("department_status", "assets_status", "finance_status", "hr_status")
            ))
        approved = self.client.post(
            f"/terminations/{termination_id}/approve", follow_redirects=True
        )
        self.assertEqual(approved.status_code, 200)
        with app.app_context():
            termination = db.session.get(TerminationRecord, termination_id)
            self.assertEqual(termination.document_generation_status, "Approved")
            self.assertTrue(all(document.status == "Approved" for document in termination.documents))
        regenerated = self.client.post(
            f"/terminations/{termination_id}/regenerate", follow_redirects=True
        )
        self.assertEqual(regenerated.status_code, 200)
        with app.app_context():
            self.assertEqual(TerminationAudit.query.filter_by(termination_id=termination_id).count(), 5)


if __name__ == "__main__":
    unittest.main()
