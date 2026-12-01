import io
import json
import sqlite3
import threading
import tempfile
import unittest
import zipfile
from http.client import HTTPConnection
from pathlib import Path

import openpyxl
from PIL import Image

import server


class ApplicationServingTests(unittest.TestCase):
    def test_root_serves_html_inline_instead_of_as_download(self):
        original_port = server.PORT
        httpd = server.ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
        server.PORT = httpd.server_port
        thread = threading.Thread(target=httpd.serve_forever, daemon=True)
        thread.start()
        try:
            connection = HTTPConnection("127.0.0.1", httpd.server_port, timeout=5)
            try:
                connection.request("GET", "/")
                response = connection.getresponse()
                content = response.read()
            finally:
                connection.close()

            self.assertEqual(response.status, 200)
            self.assertEqual(response.getheader("Content-Type"), "text/html; charset=utf-8")
            self.assertIsNone(response.getheader("Content-Disposition"))
            self.assertIn(b"<title>TRL Management System</title>", content)
        finally:
            server.PORT = original_port
            httpd.shutdown()
            thread.join()
            httpd.server_close()


class LocalDatabaseTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.original_db_path = server.DB_PATH
        server.DB_PATH = Path(self.temp_dir.name) / "test.db"
        server.initialize()

    def tearDown(self):
        server.DB_PATH = self.original_db_path
        self.temp_dir.cleanup()

    def api_request(self, method, path, body=None):
        original_port = server.PORT
        httpd = server.ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
        server.PORT = httpd.server_port
        thread = threading.Thread(target=httpd.serve_forever, daemon=True)
        thread.start()
        connection = HTTPConnection("127.0.0.1", httpd.server_port, timeout=5)
        try:
            encoded = None if body is None else json.dumps(body)
            headers = {} if encoded is None else {"Content-Type": "application/json"}
            connection.request(method, path, body=encoded, headers=headers)
            response = connection.getresponse()
            payload = response.read()
            return response.status, json.loads(payload.decode("utf-8"))
        finally:
            connection.close()
            server.PORT = original_port
            httpd.shutdown()
            thread.join()
            httpd.server_close()

    def test_seed_loads_all_132_source_criteria_and_critical_counts(self):
        with server.connect() as con:
            requirements = server.records(con, "requirements")
        self.assertEqual(len(requirements), 132)
        self.assertEqual(
            {
                trl: sum(int(row["trl"]) == trl for row in requirements)
                for trl in range(1, 10)
            },
            {1: 9, 2: 18, 3: 21, 4: 22, 5: 13, 6: 17, 7: 12, 8: 9, 9: 11},
        )
        self.assertEqual(
            {
                trl: sum(
                    int(row["trl"]) == trl and row["critical"] == "Y"
                    for row in requirements
                )
                for trl in range(1, 10)
            },
            {1: 3, 2: 6, 3: 9, 4: 9, 5: 4, 6: 11, 7: 6, 8: 5, 9: 6},
        )
        self.assertEqual(
            [row["id"] for row in requirements],
            [row["id"] for row in server.load_standard_requirements()],
        )

    def test_missing_local_config_is_created_from_the_standard_master(self):
        original_master_path = server.STANDARD_MASTER_PATH
        original_config_path = server.CONFIG_PATH
        with tempfile.TemporaryDirectory() as temp_dir:
            server.STANDARD_MASTER_PATH = Path(temp_dir) / "standard_master.json"
            server.CONFIG_PATH = Path(temp_dir) / "config.json"
            try:
                server.ensure_standard_master_assets()
                master = json.loads(server.STANDARD_MASTER_PATH.read_text(
                    encoding="utf-8"
                ))
                config = json.loads(server.CONFIG_PATH.read_text(encoding="utf-8"))
                self.assertEqual(len(master["requirements"]), 132)
                self.assertEqual(
                    config["standard_master_sha256"], master["sha256"]
                )
                self.assertTrue(config["sheet_protection_password"])
            finally:
                server.STANDARD_MASTER_PATH = original_master_path
                server.CONFIG_PATH = original_config_path

    def test_migration_preserves_existing_project_and_requirement_inputs(self):
        migration_db = Path(self.temp_dir.name) / "legacy.db"
        with sqlite3.connect(migration_db) as con:
            con.execute(
                "CREATE TABLE project (id INTEGER PRIMARY KEY, title TEXT NOT NULL DEFAULT '')"
            )
            con.execute("INSERT INTO project (id, title) VALUES (1, 'Existing project')")
            con.execute(
                """CREATE TABLE requirements (
                   id TEXT PRIMARY KEY, trl INTEGER NOT NULL, category TEXT NOT NULL,
                   criterion TEXT NOT NULL, critical TEXT NOT NULL,
                   evidence_required TEXT NOT NULL DEFAULT '',
                   technology_requirement TEXT NOT NULL DEFAULT '',
                   expected_outcome TEXT NOT NULL DEFAULT '',
                   verification_method TEXT NOT NULL DEFAULT '',
                   acceptance_criteria TEXT NOT NULL DEFAULT '',
                   activity_status TEXT NOT NULL DEFAULT 'Not Started',
                   reviewer_decision TEXT NOT NULL DEFAULT 'Pending',
                   reviewer_comments TEXT NOT NULL DEFAULT '')"""
            )
            con.execute(
                """INSERT INTO requirements
                   (id, trl, category, criterion, critical, technology_requirement,
                    reviewer_decision, reviewer_comments)
                   VALUES ('R1-01', 1, 'T', 'Old criterion', 'Y',
                           'Existing technical input', 'Not Met', 'Keep this comment')"""
            )
        con.close()

        original_db_path = server.DB_PATH
        server.DB_PATH = migration_db
        try:
            migrated = server.migrate_to_1to9()
            with server.connect() as con:
                project = con.execute("SELECT title FROM project WHERE id=1").fetchone()
                requirement = con.execute(
                    "SELECT * FROM requirements WHERE id='R1-01'"
                ).fetchone()
                total = con.execute("SELECT COUNT(*) FROM requirements").fetchone()[0]
            self.assertEqual(migrated["requirements"], 132)
            self.assertEqual(total, 132)
            self.assertEqual(project["title"], "Existing project")
            self.assertEqual(requirement["technology_requirement"], "Existing technical input")
            self.assertEqual(requirement["reviewer_decision"], "Not Met")
            self.assertEqual(requirement["reviewer_comments"], "Keep this comment")
        finally:
            server.DB_PATH = original_db_path

    def test_requirement_id_is_generated_when_not_supplied(self):
        requirement = {
            "trl": "1",
            "category": "T",
            "criterion": "Automatically identified criterion",
            "critical": "N",
            "reviewer_decision": "Pending",
        }
        with server.connect() as con:
            with con:
                first = server.save_record(con, "requirements", None, requirement, "POST")
                second = server.save_record(con, "requirements", None, requirement, "POST")

        self.assertTrue(first["id"])
        self.assertNotEqual(first["id"], second["id"])
        self.assertTrue(first["id"].startswith("R-"))

    def test_standard_requirements_are_locked_by_api_and_database(self):
        status, response = self.api_request(
            "PUT", "/api/records/requirements/R1-01",
            {"criterion": "Tampered criterion"},
        )
        self.assertEqual(status, 403)
        self.assertIn("locked", response["error"].lower())
        status, response = self.api_request(
            "POST", "/api/requirements/R1-01/progress",
            {"criterion": "Tampered criterion"},
        )
        self.assertEqual(status, 403)
        self.assertIn("fixed fields", response["error"].lower())

        status, response = self.api_request(
            "DELETE", "/api/records/requirements/R1-01"
        )
        self.assertEqual(status, 403)
        self.assertIn("cannot be deleted", response["error"].lower())

        with server.connect() as con:
            with self.assertRaises(sqlite3.IntegrityError):
                con.execute(
                    "UPDATE requirements SET criterion='Tampered' WHERE id='R1-01'"
                )
            with self.assertRaises(sqlite3.IntegrityError):
                con.execute("DELETE FROM requirements WHERE id='R1-01'")

    def test_completion_ticks_work_without_satisfying_and_are_logged(self):
        status, _ = self.api_request(
            "POST", "/api/requirements/R1-01/progress", {"completed": True}
        )
        self.assertEqual(status, 200)
        with server.connect() as con:
            row = next(
                item for item in server.state(con)["dashboard"]["requirements"]
                if item["id"] == "R1-01"
            )
            self.assertEqual(
                row["assessment_state"], "COMPLETED - NEEDS VERIFIED EVIDENCE"
            )
        status, _ = self.api_request(
            "POST", "/api/requirements/R1-01/progress", {"completed": False}
        )
        self.assertEqual(status, 200)
        with server.connect() as con:
            entries = con.execute(
                """SELECT action, summary, details FROM audit_log
                   WHERE entity='requirements' AND record_id='R1-01'
                   AND action IN ('completed','uncompleted') ORDER BY id"""
            ).fetchall()
        self.assertEqual([entry["action"] for entry in entries], ["completed", "uncompleted"])
        self.assertEqual(entries[0]["summary"], "Completed tick: 0 -> 1")
        self.assertIn('"user":', entries[0]["details"])

    def test_tampered_standard_requirements_are_detected_and_restored(self):
        with server.connect() as con:
            server.drop_standard_triggers(con)
            con.execute(
                "UPDATE requirements SET criterion='Tampered criterion' WHERE id='R1-01'"
            )
        status, state = self.api_request("GET", "/api/state")
        self.assertEqual(status, 200)
        self.assertFalse(state["standard_integrity"]["valid"])
        status, response = self.api_request(
            "POST", "/api/standard-requirements/restore", {}
        )
        self.assertEqual(status, 200, response)
        with server.connect() as con:
            integrity = server.verify_standard_requirements(con)
            requirement = con.execute(
                "SELECT criterion FROM requirements WHERE id='R1-01'"
            ).fetchone()
        self.assertTrue(integrity["valid"], integrity["errors"])
        self.assertEqual(
            requirement["criterion"],
            next(row["criterion"] for row in server.load_standard_requirements()
                 if row["id"] == "R1-01"),
        )

    def test_opening_a_gate_does_not_change_formal_declaration(self):
        with server.connect() as con:
            critical = con.execute(
                "SELECT * FROM requirements WHERE trl = 1 AND critical = 'Y'"
            ).fetchall()
            for requirement in critical:
                data = dict(requirement)
                server.update_requirement_progress(
                    con, data["id"], {"reviewer_decision": "Met"}
                )
                evidence = server.save_record(con, "evidence", None, {
                    "requirement_id": data["id"],
                    "title": f"Verified evidence for {data['id']}",
                    "category": "Research paper",
                    "verification_status": "Verified",
                }, "POST")
                self.assertEqual(evidence["trl"], "1")
        with server.connect() as con:
            result = server.state(con)
        self.assertTrue(result["dashboard"]["gates"][0]["gate_open"])
        self.assertEqual(result["dashboard"]["indicative_trl"], 1)
        self.assertEqual(result["project"]["current_trl"], "")

    def test_workbook_roundtrip_preserves_formulas_and_zero_readings(self):
        project, imported, sections = server.import_workbook(
            server.SOURCE_WORKBOOK.read_bytes()
        )
        sections[0]["included"] = False
        with server.connect() as con:
            with con:
                server.replace_from_workbook(con, project, imported, sections)
                experiment = server.save_record(con, "experiments", None, {
                    "title": "Zero baseline",
                    "trl": "1",
                }, "POST")
                server.save_record(con, "readings", None, {
                    "experiment_id": experiment["id"],
                    "parameter": "baseline",
                    "expected": "0",
                    "actual": "0",
                    "tolerance": "0",
                }, "POST")

        payload = server.workbook_export()
        workbook = openpyxl.load_workbook(io.BytesIO(payload), data_only=False)
        self.assertTrue(workbook["Research"]["A6"].value.startswith("="))
        self.assertTrue(workbook["Experiments"]["N6"].value.startswith("="))
        self.assertTrue(workbook["Readings"]["B6"].value.startswith("="))
        self.assertTrue(workbook["Readings"]["I6"].value.startswith("="))
        self.assertTrue(workbook["Readings"]["J6"].value.startswith("="))
        self.assertTrue(workbook["Evidence"]["C6"].value.startswith("="))
        self.assertEqual(workbook["Report"]["F5"].value, "N")
        self.assertTrue(workbook["Requirements"].protection.sheet)
        self.assertTrue(workbook["Requirements"]["A5"].protection.locked)
        self.assertFalse(workbook["Requirements"]["H5"].protection.locked)
        self.assertFalse(workbook["Requirements"]["V5"].protection.locked)
        self.assertTrue(workbook["Requirements"]["L5"].protection.locked)
        self.assertEqual(
            workbook["Requirements"].tables["tblRequirements"].ref, "A4:V204"
        )
        self.assertIn("TRL 4 -", workbook["Report"]["B14"].value)
        self.assertIn("TRL 9 -", workbook["Report"]["B19"].value)
        self.assertEqual(workbook["Report"]["D32"].value, '=COUNTIF(E5:E30,"MISSING")')
        workbook.close()

        _, roundtripped, report_sections = server.import_workbook(payload)
        self.assertEqual(roundtripped["readings"][0]["expected"], "0")
        self.assertEqual(roundtripped["readings"][0]["actual"], "0")
        self.assertFalse(report_sections[0]["included"])
        self.assertEqual(len(roundtripped["requirements"]), 132)
        self.assertEqual(len(report_sections), 26)
        self.assertEqual(report_sections[9]["id"], 10)
        self.assertFalse(roundtripped["requirements"][0]["completed"])

    def test_docx_and_pdf_reports_include_nine_levels_and_eight_charts(self):
        with server.connect() as con:
            snapshot = server.state(con)
        snapshot["project"].update({
            "title": "Synthetic demonstration project",
            "project_id": "SAMPLE-001",
            "current_trl": "2",
            "target_trl": "4",
        })
        snapshot["dashboard"].update({
            "declared_trl": "2",
            "target_trl": "4",
        })
        snapshot["records"]["evidence"].append({
            "id": "EV-SAMPLE", "requirement_id": "R1-01",
            "verification_status": "Verified", "title": "Synthetic evidence",
            "file_location": "sample://evidence",
        })
        snapshot["records"]["experiments"].append({
            "id": "EXP-SAMPLE", "title": "Synthetic bench test",
            "objective": "Verify a sample outcome", "activity_status": "Completed",
        })
        snapshot["records"]["readings"].append({
            "id": "RD-SAMPLE", "experiment_id": "EXP-SAMPLE",
            "expected": "10", "actual": "10", "tolerance": "0",
            "qualitative_result": "",
        })
        snapshot["records"]["lab_tests"].append({
            "id": "LT-SAMPLE", "methodology": "Synthetic method",
            "validation_status": "Validated", "results": "Synthetic result",
            "reviewer": "Sample reviewer",
        })
        snapshot["records"]["engineering"].append({
            "id": "ENG-SAMPLE", "issue_status": "Open",
            "problem": "Synthetic issue", "solution": "Synthetic resolution",
            "challenges": "",
        })
        docx_content = server.build_report_docx(snapshot, label="SAMPLE")
        pdf_content = server.build_report_pdf(snapshot, label="SAMPLE")
        chart_image = Image.open(io.BytesIO(server.create_chart(snapshot, 1)))
        self.assertAlmostEqual(chart_image.info["dpi"][0], 200, delta=0.5)
        chart_image.close()

        with zipfile.ZipFile(io.BytesIO(docx_content)) as archive:
            media = [
                name for name in archive.namelist()
                if name.startswith("word/media/") and name.endswith(".png")
            ]
            xml_content = archive.read("word/document.xml").decode("utf-8")
        self.assertEqual(len(media), 8)
        self.assertIn("SAMPLE", xml_content)
        self.assertIn("TRL 9 -", xml_content)
        self.assertTrue(pdf_content.startswith(b"%PDF"))
        self.assertGreaterEqual(pdf_content.count(b"/Subtype /Image"), 8)

    def test_report_generation_is_blocked_when_standards_are_tampered(self):
        with server.connect() as con:
            server.drop_standard_triggers(con)
            con.execute(
                "UPDATE requirements SET criterion='Tampered criterion' WHERE id='R1-01'"
            )
        status, response = self.api_request("GET", "/api/report.pdf")
        self.assertEqual(status, 409)
        self.assertIn("restore standard requirements", response["error"].lower())

    def test_chart_without_records_renders_a_placeholder_image(self):
        with server.connect() as con:
            snapshot = server.state(con)
        chart = Image.open(io.BytesIO(server.create_chart(snapshot, 8)))
        self.assertGreater(chart.width, 0)
        self.assertGreater(chart.height, 0)
        self.assertAlmostEqual(chart.info["dpi"][0], 200, delta=0.5)
        chart.close()


class AssessmentRuleTests(unittest.TestCase):
    def test_requirement_requires_verified_evidence_after_met_decision(self):
        requirement = {
            "id": "R1-01",
            "reviewer_decision": "Met",
            "critical": "Y",
            "trl": 1,
        }
        unverified = [{
            "id": "EV-001", "requirement_id": "R1-01",
            "verification_status": "Submitted",
        }]
        verified = [{
            "id": "EV-002", "requirement_id": "R1-01",
            "verification_status": "Verified",
        }]

        self.assertEqual(
            server.requirement_state(requirement, unverified, [], [])["assessment_state"],
            "MET - NEEDS VERIFIED EVIDENCE",
        )
        self.assertEqual(
            server.requirement_state(requirement, verified, [], [])["assessment_state"],
            "SATISFIED",
        )

    def test_cumulative_gate_does_not_skip_an_open_lower_level(self):
        data = {
            "requirements": [
                {"id": "R1-01", "trl": 1, "critical": "Y", "reviewer_decision": "Pending"},
                {"id": "R2-01", "trl": 2, "critical": "Y", "reviewer_decision": "Met"},
            ],
            "evidence": [{
                "id": "EV-001", "requirement_id": "R2-01",
                "verification_status": "Verified",
            }],
            "experiments": [],
            "readings": [],
            "lab_tests": [],
            "research": [],
            "engineering": [],
        }
        dashboard = server.calculate_dashboard(
            {"current_trl": "", "target_trl": "2"}, data
        )
        self.assertFalse(dashboard["gates"][1]["cumulative_open"])
        self.assertEqual(dashboard["evidence_supported_trl"], 0)

    def test_na_is_not_applicable_and_does_not_count_as_open(self):
        requirement = {"id": "R1-01", "reviewer_decision": "N/A", "critical": "Y"}
        state = server.requirement_state(requirement, [], [], [])
        self.assertEqual(state["assessment_state"], "NOT APPLICABLE")
        self.assertEqual(state["evidence_gap"], "")

    def test_quantitative_reading_uses_absolute_tolerance(self):
        reading = {"expected": "12", "actual": "10", "tolerance": "2"}
        self.assertEqual(server.reading_result(reading)["pass_fail"], "PASS")
        reading["actual"] = "9.99"
        self.assertEqual(server.reading_result(reading)["pass_fail"], "FAIL")

    def test_manual_qualitative_result_takes_precedence(self):
        reading = {
            "expected": "12", "actual": "99", "tolerance": "0",
            "qualitative_result": "Pass",
        }
        self.assertEqual(server.reading_result(reading)["pass_fail"], "PASS")

    def test_empty_trl_does_not_open_a_gate(self):
        data = {
            "requirements": [],
            "evidence": [],
            "experiments": [],
            "readings": [],
            "lab_tests": [],
            "research": [],
            "engineering": [],
        }
        dashboard = server.calculate_dashboard(
            {"current_trl": "", "target_trl": ""}, data
        )
        self.assertEqual(dashboard["indicative_trl"], 0)
        self.assertTrue(all(not gate["gate_open"] for gate in dashboard["gates"]))


if __name__ == "__main__":
    unittest.main()
