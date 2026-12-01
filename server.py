from __future__ import annotations

import json
import hashlib
import getpass
import matplotlib
import re
import secrets
import sqlite3
import string
import traceback
from collections import Counter
from contextlib import contextmanager
from copy import copy
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from threading import Lock
from xml.sax.saxutils import escape as xml_escape
from urllib.parse import unquote, urlparse

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches
from openpyxl import load_workbook
from openpyxl.styles import Protection
from openpyxl.worksheet.table import TableColumn
from openpyxl.worksheet.datavalidation import DataValidation
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image as PDFImage
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer


ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
DB_PATH = DATA_DIR / "trl_management.db"
SOURCE_WORKBOOK = DATA_DIR / "TRL_Management_System 1to9.xlsx"
STANDARD_MASTER_PATH = DATA_DIR / "standard_requirements_master.json"
CONFIG_PATH = ROOT / "config.json"
MAX_BODY = 15 * 1024 * 1024
HOST = "127.0.0.1"
PORT = 8765
LOCAL_OWNER = getpass.getuser()
STANDARD_FIXED_FIELDS = (
    "id", "trl", "category", "criterion", "critical", "evidence_required",
    "trl_definition", "is_standard", "standard_order", "activity_status",
)
REQUIREMENT_PROGRESS_FIELDS = (
    "completed", "technology_requirement", "expected_outcome",
    "verification_method", "acceptance_criteria", "reviewer_decision",
    "reviewer_comments",
)

TRL_DEFINITIONS = {
    1: "Basic principles observed and reported",
    2: "Technology concept formulated",
    3: "Experimental proof of concept",
    4: "Component and/or system validation in lab",
    5: "Laboratory scale, similar system validation in relevant environment",
    6: "Engineering/pilot-scale prototype demonstrated in relevant environment",
    7: "Full scale system prototype demonstration in operational environment",
    8: "System complete and qualified through test and demonstration",
    9: "Actual system proven in operational environment over full range of expected conditions",
}
VALID_TRL_VALUES = {str(level) for level in TRL_DEFINITIONS}

REPORT_SECTIONS = [
    "Executive Summary",
    "Project Background",
    "Technology Description",
    "Problem Statement",
    "Research and Scientific Foundation",
    "TRL Assessment Methodology",
    "TRL 1 - Basic Principles Observed and Reported",
    "TRL 2 - Technology Concept and/or Application Formulated",
    "TRL 3 - Experimental Proof of Concept",
    *[
        f"TRL {trl} - {definition}"
        for trl, definition in TRL_DEFINITIONS.items()
        if trl > 3
    ],
    "Research and Development Activities",
    "Engineering Solutions",
    "Experimental Methodology",
    "Laboratory Results",
    "Technical Analysis",
    "Validation and Verification",
    "Evidence Register",
    "Limitations and Technical Challenges",
    "Conclusion",
    "Recommendations and Future Work",
    "References and Appendices",
]
CHART_TITLES = [
    "Requirements by TRL: satisfied vs pending",
    "Completion percentage per TRL",
    "Critical criteria and cumulative gate status",
    "TRL progression: declared, evidence-supported, target",
    "Evidence coverage per TRL",
    "Requirements by category: total vs completed",
    "Experiment, reading, and laboratory test results",
    "Engineering issues: open vs closed",
]
CHART_CAPTIONS = [
    "Counts of applicable requirements by TRL. Interpretation: pending requirements remain unsatisfied; completion percentages do not award a TRL.",
    "Satisfied requirements as a percentage of applicable requirements. Interpretation: the target marker is a planning reference, not a readiness decision.",
    "Critical criteria satisfied versus open. Interpretation: a level is Ready only when its cumulative critical gate, including all lower levels, is satisfied.",
    "Declared, evidence-supported, and target TRL values. Interpretation: evidence-supported progress does not change the manually declared TRL.",
    "Requirements grouped by linked evidence verification. Interpretation: only verified evidence can support satisfaction alongside a Met reviewer decision.",
    "Standard and custom requirements by category, alongside completion ticks. Interpretation: a completion tick alone does not satisfy a requirement.",
    "Experiment outcomes, quantitative reading outcomes, and laboratory validation statuses. Interpretation: missing readings are shown separately from failed tests.",
    "Engineering records grouped by issue status. Interpretation: unresolved and in-progress issues remain open.",
]
CHART_LOCK = Lock()

PROJECT_FIELDS = [
    "title", "technology_name", "project_id", "organization", "principal_investigator",
    "team_members", "start_date", "current_trl", "target_trl", "technology_domain",
    "description", "problem_statement", "proposed_solution", "objectives",
]

SCHEMAS = {
    "requirements": {
        "id": "id",
        "fields": [
            "id", "trl", "category", "criterion", "critical", "evidence_required",
            "technology_requirement", "expected_outcome", "verification_method",
            "acceptance_criteria", "activity_status", "reviewer_decision",
            "reviewer_comments", "completed",
        ],
    },
    "research": {
        "id": "id",
        "fields": [
            "id", "trl", "category", "title", "detail", "source", "requirement_id",
            "activity_status",
        ],
    },
    "experiments": {
        "id": "id",
        "fields": [
            "id", "trl", "requirement_id", "title", "date", "objective", "equipment",
            "calibration", "activity_status", "observations", "deviations", "results",
            "remarks",
        ],
    },
    "readings": {
        "id": "id",
        "fields": [
            "id", "experiment_id", "trl", "parameter", "expected", "actual", "units",
            "tolerance", "qualitative_result", "observations", "remarks",
        ],
    },
    "engineering": {
        "id": "id",
        "fields": [
            "id", "trl", "requirement_id", "problem", "solution", "methodology",
            "specifications", "calculations", "implementation", "components",
            "iterations", "challenges", "corrective_actions",
            "performance_improvements", "validation_results", "issue_status",
            "activity_status",
        ],
    },
    "lab_tests": {
        "id": "id",
        "fields": [
            "id", "trl", "requirement_id", "methodology", "environment", "setup",
            "equipment", "parameters", "expected_performance", "observed_performance",
            "results", "validation_status", "evidence_id", "report_reference",
            "reviewer", "reviewer_comments", "review_date",
        ],
    },
    "evidence": {
        "id": "id",
        "fields": [
            "id", "requirement_id", "trl", "title", "category", "description",
            "file_name", "file_location", "upload_date", "version",
            "verification_status", "reviewer_comments", "linked_record_id",
        ],
    },
}

TABLE_CREATE = """
CREATE TABLE IF NOT EXISTS project (
  id INTEGER PRIMARY KEY CHECK (id = 1),
  title TEXT NOT NULL DEFAULT '', technology_name TEXT NOT NULL DEFAULT '',
  project_id TEXT NOT NULL DEFAULT '', organization TEXT NOT NULL DEFAULT '',
  principal_investigator TEXT NOT NULL DEFAULT '', team_members TEXT NOT NULL DEFAULT '',
  start_date TEXT NOT NULL DEFAULT '', current_trl TEXT NOT NULL DEFAULT '',
  target_trl TEXT NOT NULL DEFAULT '', technology_domain TEXT NOT NULL DEFAULT '',
  description TEXT NOT NULL DEFAULT '', problem_statement TEXT NOT NULL DEFAULT '',
  proposed_solution TEXT NOT NULL DEFAULT '', objectives TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS requirements (
  id TEXT PRIMARY KEY, trl INTEGER NOT NULL, category TEXT NOT NULL,
  criterion TEXT NOT NULL, critical TEXT NOT NULL, evidence_required TEXT NOT NULL DEFAULT '',
  technology_requirement TEXT NOT NULL DEFAULT '', expected_outcome TEXT NOT NULL DEFAULT '',
  verification_method TEXT NOT NULL DEFAULT '', acceptance_criteria TEXT NOT NULL DEFAULT '',
  activity_status TEXT NOT NULL DEFAULT 'Not Started',
  reviewer_decision TEXT NOT NULL DEFAULT 'Pending', reviewer_comments TEXT NOT NULL DEFAULT '',
  trl_definition TEXT NOT NULL DEFAULT '', is_standard INTEGER NOT NULL DEFAULT 0,
  standard_order INTEGER, completed INTEGER NOT NULL DEFAULT 0,
  owner TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS research (
  id TEXT PRIMARY KEY, trl INTEGER, category TEXT NOT NULL DEFAULT '',
  title TEXT NOT NULL DEFAULT '', detail TEXT NOT NULL DEFAULT '', source TEXT NOT NULL DEFAULT '',
  requirement_id TEXT REFERENCES requirements(id), activity_status TEXT NOT NULL DEFAULT 'Not Started'
);
CREATE TABLE IF NOT EXISTS experiments (
  id TEXT PRIMARY KEY, trl INTEGER, requirement_id TEXT REFERENCES requirements(id),
  title TEXT NOT NULL DEFAULT '', date TEXT NOT NULL DEFAULT '', objective TEXT NOT NULL DEFAULT '',
  equipment TEXT NOT NULL DEFAULT '', calibration TEXT NOT NULL DEFAULT '',
  activity_status TEXT NOT NULL DEFAULT 'Not Started', observations TEXT NOT NULL DEFAULT '',
  deviations TEXT NOT NULL DEFAULT '', results TEXT NOT NULL DEFAULT '', remarks TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS readings (
  id TEXT PRIMARY KEY, experiment_id TEXT NOT NULL REFERENCES experiments(id),
  trl INTEGER, parameter TEXT NOT NULL DEFAULT '', expected TEXT NOT NULL DEFAULT '',
  actual TEXT NOT NULL DEFAULT '', units TEXT NOT NULL DEFAULT '', tolerance TEXT NOT NULL DEFAULT '',
  qualitative_result TEXT NOT NULL DEFAULT '', observations TEXT NOT NULL DEFAULT '',
  remarks TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS engineering (
  id TEXT PRIMARY KEY, trl INTEGER, requirement_id TEXT REFERENCES requirements(id),
  problem TEXT NOT NULL DEFAULT '', solution TEXT NOT NULL DEFAULT '',
  methodology TEXT NOT NULL DEFAULT '', specifications TEXT NOT NULL DEFAULT '',
  calculations TEXT NOT NULL DEFAULT '', implementation TEXT NOT NULL DEFAULT '',
  components TEXT NOT NULL DEFAULT '', iterations TEXT NOT NULL DEFAULT '',
  challenges TEXT NOT NULL DEFAULT '', corrective_actions TEXT NOT NULL DEFAULT '',
  performance_improvements TEXT NOT NULL DEFAULT '', validation_results TEXT NOT NULL DEFAULT '',
  issue_status TEXT NOT NULL DEFAULT 'Open', activity_status TEXT NOT NULL DEFAULT 'Not Started'
);
CREATE TABLE IF NOT EXISTS evidence (
  id TEXT PRIMARY KEY, requirement_id TEXT NOT NULL REFERENCES requirements(id),
  trl INTEGER NOT NULL, title TEXT NOT NULL DEFAULT '', category TEXT NOT NULL DEFAULT '',
  description TEXT NOT NULL DEFAULT '', file_name TEXT NOT NULL DEFAULT '',
  file_location TEXT NOT NULL DEFAULT '', upload_date TEXT NOT NULL DEFAULT '',
  version TEXT NOT NULL DEFAULT '1', verification_status TEXT NOT NULL DEFAULT 'Planned',
  reviewer_comments TEXT NOT NULL DEFAULT '', linked_record_id TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS lab_tests (
  id TEXT PRIMARY KEY, trl INTEGER, requirement_id TEXT REFERENCES requirements(id),
  methodology TEXT NOT NULL DEFAULT '', environment TEXT NOT NULL DEFAULT '',
  setup TEXT NOT NULL DEFAULT '', equipment TEXT NOT NULL DEFAULT '',
  parameters TEXT NOT NULL DEFAULT '', expected_performance TEXT NOT NULL DEFAULT '',
  observed_performance TEXT NOT NULL DEFAULT '', results TEXT NOT NULL DEFAULT '',
  validation_status TEXT NOT NULL DEFAULT 'Planned',
  evidence_id TEXT REFERENCES evidence(id), report_reference TEXT NOT NULL DEFAULT '',
  reviewer TEXT NOT NULL DEFAULT '', reviewer_comments TEXT NOT NULL DEFAULT '',
  review_date TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS report_sections (
  id INTEGER PRIMARY KEY, title TEXT NOT NULL, included INTEGER NOT NULL DEFAULT 1
);
CREATE TABLE IF NOT EXISTS audit_log (
  id INTEGER PRIMARY KEY AUTOINCREMENT, entity TEXT NOT NULL, record_id TEXT NOT NULL,
  action TEXT NOT NULL, changed_at TEXT NOT NULL, summary TEXT NOT NULL, details TEXT NOT NULL
);
"""

PREFIXES = {
    "requirements": "R",
    "research": "RS",
    "experiments": "EXP",
    "readings": "RD",
    "engineering": "ENG",
    "lab_tests": "LT",
    "evidence": "EV",
}

ENUMS = {
    "category": {"T", "M", "P"},
    "critical": {"Y", "N"},
    "activity_status": {"Not Started", "Planned", "In Progress", "Completed", "Verified"},
    "reviewer_decision": {"Pending", "Met", "Not Met", "N/A"},
    "verification_method": {
        "Laboratory experiment", "Simulation", "Analytical calculation",
        "Literature review", "Inspection / document review", "Demonstration", "Other",
    },
    "category_evidence": {
        "Research paper", "Technical report", "Laboratory report", "Experimental dataset",
        "Photograph", "Video", "CAD file", "Simulation result", "Design document",
        "Calculation", "Test certificate", "Prototype documentation",
    },
    "verification_status": {"Planned", "Submitted", "Under Review", "Verified", "Rejected"},
    "issue_status": {"Open", "In Progress", "Resolved", "Closed"},
    "validation_status": {
        "Planned", "In Progress", "Completed - Pending Review", "Validated", "Failed",
    },
    "research_category": {
        "Research Topic", "Research Objective", "Literature Review", "Paper / Reference",
        "Existing Technology", "Research Gap", "Scientific Principle",
        "Theoretical Calculation", "Mathematical Model", "Hypothesis",
        "Research Conclusion", "Future Research Direction",
    },
    "qualitative_result": {"", "Pass", "Fail"},
}

IMPORT_SHEETS = {
    "requirements": ("Requirements", 5),
    "research": ("Research", 5),
    "experiments": ("Experiments", 5),
    "readings": ("Readings", 5),
    "engineering": ("Engineering", 5),
    "lab_tests": ("LabTests", 5),
    "evidence": ("Evidence", 5),
}


class APIError(Exception):
    def __init__(self, status: int, message: str):
        super().__init__(message)
        self.status = status


@contextmanager
def connect():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    try:
        yield con
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()


def canonical_master_payload(requirements):
    return {"version": 1, "requirements": requirements}


def master_checksum(payload):
    encoded = json.dumps(
        payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")
    ).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


def ensure_standard_master_assets():
    if not STANDARD_MASTER_PATH.exists():
        fields = (
            "id", "trl", "trl_definition", "category", "criterion",
            "critical", "evidence_required",
        )
        requirements = [
            {field: row[field] for field in fields}
            for row in load_standard_requirements()
        ]
        payload = canonical_master_payload(requirements)
        checksum = master_checksum(payload)
        STANDARD_MASTER_PATH.write_text(
            json.dumps(dict(payload, sha256=checksum), ensure_ascii=False, indent=2)
            + "\n",
            encoding="utf-8",
        )

    if not CONFIG_PATH.exists():
        master = json.loads(STANDARD_MASTER_PATH.read_text(encoding="utf-8"))
        if master.get("version") != 1 or not isinstance(master.get("requirements"), list):
            raise ValueError("The standard requirements master has an unsupported format.")
        checksum = master_checksum(
            canonical_master_payload(master["requirements"])
        )
        if master.get("sha256") != checksum:
            raise ValueError("The standard requirements master checksum is invalid.")
        password_chars = string.ascii_letters + string.digits
        protection_password = "".join(
            secrets.choice(password_chars) for _ in range(15)
        )
        CONFIG_PATH.write_text(
            json.dumps({
                "standard_master_sha256": checksum,
                "sheet_protection_password": protection_password,
            }, indent=2) + "\n",
            encoding="utf-8",
        )


def load_standard_master():
    config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    document = json.loads(STANDARD_MASTER_PATH.read_text(encoding="utf-8"))
    if document.get("version") != 1 or not isinstance(document.get("requirements"), list):
        raise ValueError("The standard requirements master has an unsupported format.")
    payload = canonical_master_payload(document["requirements"])
    checksum = master_checksum(payload)
    if document.get("sha256") != checksum:
        raise ValueError("The standard requirements master checksum is invalid.")
    if config.get("standard_master_sha256") != checksum:
        raise ValueError("The configured standard requirements checksum does not match.")
    requirements = document["requirements"]
    required_fields = {
        "id", "trl", "trl_definition", "category", "criterion",
        "critical", "evidence_required",
    }
    if any(
        not isinstance(row, dict) or set(row) != required_fields
        for row in requirements
    ):
        raise ValueError("The standard requirements master contains an invalid entry.")
    ids = [row.get("id") for row in requirements if isinstance(row, dict)]
    if len(requirements) != 132 or len(ids) != len(requirements) or len(set(ids)) != 132:
        raise ValueError("The standard requirements master must contain 132 unique IDs.")
    return requirements


def verify_standard_requirements(con):
    try:
        master = load_standard_master()
    except (OSError, json.JSONDecodeError, TypeError, ValueError) as exc:
        return {"valid": False, "errors": [str(exc)], "expected_count": 132}

    actual_rows = [
        dict(row) for row in con.execute(
            """SELECT id, trl, trl_definition, category, criterion, critical,
                      evidence_required, is_standard, standard_order
               FROM requirements WHERE is_standard=1 ORDER BY standard_order"""
        )
    ]
    errors = []
    expected_ids = [row["id"] for row in master]
    actual_ids = [row["id"] for row in actual_rows]
    if actual_ids != expected_ids:
        errors.append("Standard requirement IDs are missing, extra, or out of order.")
    for index, expected in enumerate(master, start=1):
        actual = con.execute(
            """SELECT id, trl, trl_definition, category, criterion, critical,
                      evidence_required, is_standard, standard_order
               FROM requirements WHERE id=?""",
            (expected["id"],),
        ).fetchone()
        if not actual:
            continue
        actual = dict(actual)
        if actual["is_standard"] != 1 or actual["standard_order"] != index:
            errors.append(f"{expected['id']} has invalid standard metadata.")
        changed = [
            field for field in expected
            if actual[field] != expected[field]
        ]
        if changed:
            errors.append(f"{expected['id']} has changed fixed fields: {', '.join(changed)}.")
    return {
        "valid": not errors,
        "errors": errors,
        "expected_count": len(master),
        "actual_count": len(actual_rows),
    }


def create_standard_triggers(con):
    actor = LOCAL_OWNER.replace("'", "''")
    con.executescript("""
    CREATE TRIGGER IF NOT EXISTS prevent_standard_requirement_delete
    BEFORE DELETE ON requirements
    WHEN OLD.is_standard = 1
    BEGIN
      SELECT RAISE(ABORT, 'Standard requirements cannot be deleted.');
    END;
    CREATE TRIGGER IF NOT EXISTS prevent_standard_requirement_changes
    BEFORE UPDATE ON requirements
    WHEN OLD.is_standard = 1 AND (
      OLD.id IS NOT NEW.id OR
      OLD.trl IS NOT NEW.trl OR
      OLD.category IS NOT NEW.category OR
      OLD.criterion IS NOT NEW.criterion OR
      OLD.critical IS NOT NEW.critical OR
      OLD.evidence_required IS NOT NEW.evidence_required OR
      OLD.trl_definition IS NOT NEW.trl_definition OR
      OLD.is_standard IS NOT NEW.is_standard OR
      OLD.standard_order IS NOT NEW.standard_order OR
      OLD.activity_status IS NOT NEW.activity_status
    )
    BEGIN
      SELECT RAISE(ABORT, 'Fixed fields on standard requirements cannot be changed.');
    END;
    """)
    con.executescript(f"""
    CREATE TRIGGER IF NOT EXISTS log_standard_requirement_completed
    AFTER UPDATE OF completed ON requirements
    WHEN OLD.is_standard = 1 AND OLD.completed IS NOT NEW.completed
    BEGIN
      INSERT INTO audit_log
        (entity, record_id, action, changed_at, summary, details)
      VALUES (
        'requirements',
        NEW.id,
        CASE WHEN NEW.completed=1 THEN 'completed' ELSE 'uncompleted' END,
        datetime('now', 'localtime'),
        'Completed tick: ' || OLD.completed || ' -> ' || NEW.completed,
        '{{"user":"{actor}","old":' || OLD.completed || ',"new":' || NEW.completed || '}}'
      );
    END;
    """)


def drop_standard_triggers(con):
    con.executescript("""
    DROP TRIGGER IF EXISTS prevent_standard_requirement_delete;
    DROP TRIGGER IF EXISTS prevent_standard_requirement_changes;
    DROP TRIGGER IF EXISTS log_standard_requirement_completed;
    """)


def restore_standard_requirements(con):
    master = load_standard_master()
    drop_standard_triggers(con)
    try:
        canonical_ids = {row["id"] for row in master}
        unexpected = con.execute(
            "SELECT id FROM requirements WHERE is_standard=1"
        ).fetchall()
        for row in unexpected:
            if row["id"] not in canonical_ids:
                con.execute(
                    """UPDATE requirements SET is_standard=0, standard_order=NULL,
                       owner=? WHERE id=?""",
                    (LOCAL_OWNER, row["id"]),
                )

        for order, requirement in enumerate(master, start=1):
            existing = con.execute(
                "SELECT 1 FROM requirements WHERE id=?", (requirement["id"],)
            ).fetchone()
            values = (
                requirement["trl"], requirement["trl_definition"],
                requirement["category"], requirement["criterion"],
                requirement["critical"], requirement["evidence_required"],
                order, requirement["id"],
            )
            if existing:
                con.execute(
                    """UPDATE requirements SET trl=?, trl_definition=?, category=?,
                       criterion=?, critical=?, evidence_required=?, is_standard=1,
                       standard_order=?, owner='' WHERE id=?""",
                    values,
                )
            else:
                con.execute(
                    """INSERT INTO requirements
                       (id, trl, trl_definition, category, criterion, critical,
                        evidence_required, is_standard, standard_order, owner)
                       VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?, '')""",
                    (
                        requirement["id"], requirement["trl"],
                        requirement["trl_definition"], requirement["category"],
                        requirement["criterion"], requirement["critical"],
                        requirement["evidence_required"], order,
                    ),
                )
        audit(
            con, "requirements", "standard", "restored",
            "Standard requirements restored from the checksummed master",
            {"user": LOCAL_OWNER, "count": len(master)},
        )
    finally:
        create_standard_triggers(con)


def initialize():
    DATA_DIR.mkdir(exist_ok=True)
    ensure_standard_master_assets()
    if database_requires_upgrade():
        migrate_to_1to9()
    with connect() as con:
        con.executescript(TABLE_CREATE)
        con.execute("INSERT OR IGNORE INTO project (id) VALUES (1)")
        if con.execute("SELECT COUNT(*) FROM report_sections").fetchone()[0] == 0:
            con.executemany(
                "INSERT INTO report_sections (title, included) VALUES (?, 1)",
                [(title,) for title in REPORT_SECTIONS],
            )
        if con.execute("SELECT COUNT(*) FROM requirements").fetchone()[0] == 0:
            seed_requirements(con)
        create_standard_triggers(con)
        verify_standard_requirements(con)


def database_requires_upgrade():
    if not DB_PATH.exists():
        return False
    con = sqlite3.connect(DB_PATH)
    try:
        table_exists = con.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='requirements'"
        ).fetchone()
        if not table_exists:
            return False
        columns = {
            row[1] for row in con.execute("PRAGMA table_info(requirements)")
        }
        return not {
            "trl_definition", "is_standard", "standard_order", "completed", "owner"
        }.issubset(columns)
    finally:
        con.close()


def load_standard_requirements():
    if not SOURCE_WORKBOOK.exists():
        raise FileNotFoundError(f"Source workbook not found: {SOURCE_WORKBOOK}")
    workbook = load_workbook(SOURCE_WORKBOOK, data_only=True, read_only=True)
    try:
        ws = workbook["Requirements"]
        rows = []
        for values in ws.iter_rows(min_row=5, values_only=True):
            requirement_id = values[0]
            if not requirement_id:
                continue
            trl_value = values[1]
            if not isinstance(trl_value, (int, float)):
                raise ValueError(f"Requirement {requirement_id} has an invalid TRL value.")
            trl = int(trl_value)
            rows.append({
                "id": str(requirement_id),
                "trl": trl,
                "category": str(values[3] or ""),
                "criterion": str(values[4] or ""),
                "critical": str(values[5] or "N"),
                "evidence_required": str(values[6] or ""),
                "technology_requirement": str(values[7] or ""),
                "expected_outcome": str(values[8] or ""),
                "verification_method": str(values[9] or ""),
                "acceptance_criteria": str(values[10] or ""),
                "activity_status": str(values[11] or "Not Started"),
                "reviewer_decision": str(values[12] or "Pending"),
                "reviewer_comments": str(values[13] or ""),
                "trl_definition": str(
                    values[2] or TRL_DEFINITIONS[trl]
                ),
                "standard_order": len(rows) + 1,
            })
        return rows
    finally:
        workbook.close()


def seed_requirements(con):
    rows = load_standard_requirements()
    fields = [
        "id", "trl", "category", "criterion", "critical", "evidence_required",
        "technology_requirement", "expected_outcome", "verification_method",
        "acceptance_criteria", "activity_status", "reviewer_decision",
        "reviewer_comments", "trl_definition", "is_standard", "standard_order",
        "completed", "owner",
    ]
    con.executemany(
        """INSERT OR IGNORE INTO requirements
        (id, trl, category, criterion, critical, evidence_required, technology_requirement,
         expected_outcome, verification_method, acceptance_criteria, activity_status,
         reviewer_decision, reviewer_comments, trl_definition, is_standard,
         standard_order, completed, owner)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, 0, '')""",
        [tuple(row[field] for field in fields[:14]) + (row["standard_order"],) for row in rows],
    )


def row_dict(row):
    return dict(row) if row else None


def migrate_to_1to9():
    standard = load_standard_requirements()
    with connect() as con:
        con.executescript(TABLE_CREATE)
        con.execute("INSERT OR IGNORE INTO project (id) VALUES (1)")
        requirement_columns = {
            row["name"] for row in con.execute("PRAGMA table_info(requirements)")
        }
        additions = {
            "trl_definition": "TEXT NOT NULL DEFAULT ''",
            "is_standard": "INTEGER NOT NULL DEFAULT 0",
            "standard_order": "INTEGER",
            "completed": "INTEGER NOT NULL DEFAULT 0",
            "owner": "TEXT NOT NULL DEFAULT ''",
        }
        for name, declaration in additions.items():
            if name not in requirement_columns:
                con.execute(f"ALTER TABLE requirements ADD COLUMN {name} {declaration}")

        for requirement in standard:
            existing = con.execute(
                "SELECT 1 FROM requirements WHERE id = ?", (requirement["id"],)
            ).fetchone()
            fixed_values = (
                requirement["trl"], requirement["category"], requirement["criterion"],
                requirement["critical"], requirement["evidence_required"],
                requirement["trl_definition"], requirement["standard_order"],
                requirement["id"],
            )
            if existing:
                con.execute(
                    """UPDATE requirements SET trl=?, category=?, criterion=?, critical=?,
                       evidence_required=?, trl_definition=?, is_standard=1,
                       standard_order=? WHERE id=?""",
                    fixed_values,
                )
            else:
                fields = [
                    "id", "trl", "category", "criterion", "critical",
                    "evidence_required", "technology_requirement", "expected_outcome",
                    "verification_method", "acceptance_criteria", "activity_status",
                    "reviewer_decision", "reviewer_comments", "trl_definition",
                    "is_standard", "standard_order", "completed", "owner",
                ]
                con.execute(
                    f"INSERT INTO requirements ({', '.join(fields)}) VALUES "
                    f"({', '.join('?' for _ in fields)})",
                    tuple(requirement[field] for field in fields[:14])
                    + (1, requirement["standard_order"], 0, ""),
                )
        con.execute(
            "UPDATE requirements SET owner=? WHERE is_standard=0 AND owner=''",
            (LOCAL_OWNER,),
        )

        previous_sections = {
            row["title"]: row["included"]
            for row in con.execute("SELECT title, included FROM report_sections")
        }
        con.execute("DELETE FROM report_sections")
        con.executemany(
            "INSERT INTO report_sections (id, title, included) VALUES (?, ?, ?)",
            [
                (
                    index,
                    title,
                    1 if title.startswith("TRL ") else previous_sections.get(title, 1),
                )
                for index, title in enumerate(REPORT_SECTIONS, start=1)
            ],
        )
        create_standard_triggers(con)
    return {"requirements": len(standard), "report_sections": len(REPORT_SECTIONS)}


def records(con, collection):
    if collection not in SCHEMAS:
        raise APIError(404, "Unknown record collection.")
    if collection == "requirements":
        return [dict(row) for row in con.execute(
            """SELECT * FROM requirements
               ORDER BY CASE WHEN is_standard=1 THEN 0 ELSE 1 END,
                        standard_order, id"""
        )]
    return [dict(row) for row in con.execute(f"SELECT * FROM {collection} ORDER BY id")]


def state(con):
    project = dict(con.execute("SELECT * FROM project WHERE id = 1").fetchone())
    data = {name: records(con, name) for name in SCHEMAS}
    sections = [dict(row) for row in con.execute(
        "SELECT id, title, included FROM report_sections ORDER BY id"
    )]
    audit = [dict(row) for row in con.execute(
        "SELECT * FROM audit_log ORDER BY id DESC LIMIT 100"
    )]
    return {
        "project": project,
        "records": data,
        "report_sections": sections,
        "audit_log": audit,
        "dashboard": calculate_dashboard(project, data),
        "trl_definitions": TRL_DEFINITIONS,
        "standard_integrity": verify_standard_requirements(con),
    }


def as_number(value, name):
    try:
        number = float(value)
    except (TypeError, ValueError):
        raise APIError(400, f"{name} must be a valid number.")
    if number != number or abs(number) == float("inf"):
        raise APIError(400, f"{name} must be finite.")
    return number


def reading_result(reading):
    manual = reading.get("qualitative_result", "")
    if manual:
        return {"deviation": "", "pass_fail": manual.upper()}
    if reading.get("expected", "") == "" or reading.get("actual", "") == "":
        return {"deviation": "", "pass_fail": "INCOMPLETE"}
    expected = as_number(reading["expected"], "Expected value")
    actual = as_number(reading["actual"], "Actual reading")
    if reading.get("tolerance", "") == "":
        return {"deviation": str(actual - expected), "pass_fail": "CHECK VALUES"}
    tolerance = as_number(reading["tolerance"], "Tolerance")
    if tolerance < 0:
        raise APIError(400, "Tolerance cannot be negative.")
    deviation = actual - expected
    return {
        "deviation": str(deviation),
        "pass_fail": "PASS" if abs(deviation) <= tolerance else "FAIL",
    }


def requirement_state(requirement, evidence, experiments, lab_tests):
    linked = [item for item in evidence if item["requirement_id"] == requirement["id"]]
    verified = [item for item in linked if item["verification_status"] == "Verified"]
    failed_exp = [
        item for item in experiments
        if item.get("requirement_id") == requirement["id"]
        and item.get("pass_fail") == "FAIL"
    ]
    failed_lab = [
        item for item in lab_tests
        if item.get("requirement_id") == requirement["id"]
        and item.get("validation_status") == "Failed"
    ]
    decision = requirement["reviewer_decision"]
    completed = bool(requirement.get("completed", 0))
    if decision == "N/A":
        assessment = "NOT APPLICABLE"
    elif decision == "Not Met":
        assessment = "NOT MET"
    elif decision == "Met" and verified:
        assessment = "SATISFIED"
    elif completed and not verified:
        assessment = "COMPLETED - NEEDS VERIFIED EVIDENCE"
    elif decision == "Met":
        assessment = "MET - NEEDS VERIFIED EVIDENCE"
    else:
        assessment = "OPEN"
    if decision == "N/A":
        gap = ""
    elif not linked:
        gap = "NO EVIDENCE"
    elif not verified:
        gap = "EVIDENCE UNVERIFIED"
    elif failed_exp or failed_lab:
        gap = "FAILED TEST LINKED"
    else:
        gap = "OK"
    return {
        "assessment_state": assessment,
        "evidence_gap": gap,
        "evidence_count": len(linked),
        "verified_evidence_count": len(verified),
        "failed_tests_count": len(failed_exp) + len(failed_lab),
    }


def calculate_dashboard(project, data):
    requirements = data["requirements"]
    readings = data["readings"]
    exp_results = {}
    for experiment in data["experiments"]:
        linked = [r for r in readings if r["experiment_id"] == experiment["id"]]
        results = [reading_result(r)["pass_fail"] for r in linked]
        exp_results[experiment["id"]] = (
            "NO READINGS" if not results else "FAIL" if "FAIL" in results else "PASS"
        )
    experiments = [
        dict(item, pass_fail=exp_results.get(item["id"], "NO READINGS"))
        for item in data["experiments"]
    ]
    enriched = []
    gates = []
    cumulative = True
    for trl in range(1, len(TRL_DEFINITIONS) + 1):
        applicable = [
            r for r in requirements if int(r["trl"]) == trl
            and r["reviewer_decision"] != "N/A"
        ]
        critical = [r for r in applicable if r["critical"] == "Y"]
        states = {
            r["id"]: requirement_state(r, data["evidence"], experiments, data["lab_tests"])
            for r in applicable
        }
        open_critical = [
            r for r in critical if states[r["id"]]["assessment_state"] != "SATISFIED"
        ]
        gate = bool(critical) and not open_critical
        cumulative = cumulative and gate
        satisfied = sum(
            1 for r in applicable
            if states[r["id"]]["assessment_state"] == "SATISFIED"
        )
        enriched.extend(dict(r, **requirement_state(
            r, data["evidence"], experiments, data["lab_tests"]
        )) for r in requirements if int(r["trl"]) == trl)
        gates.append({
            "trl": trl,
            "requirements": len(applicable),
            "satisfied": satisfied,
            "pending": len(applicable) - satisfied,
            "critical": len(critical),
            "critical_open": len(open_critical),
            "completion": round(100 * satisfied / len(applicable)) if applicable else 0,
            "gate_open": gate,
            "cumulative_open": cumulative,
        })
    indicative = 0
    for item in gates:
        if not item["cumulative_open"]:
            break
        indicative = item["trl"]
    applicable_requirements = [
        r for r in requirements if r["reviewer_decision"] != "N/A"
    ]
    total = len(applicable_requirements)
    satisfied_total = sum(r["assessment_state"] == "SATISFIED" for r in enriched)
    return {
        "gates": gates,
        "indicative_trl": indicative,
        "evidence_supported_trl": indicative,
        "declared_trl": project.get("current_trl") or "",
        "target_trl": project.get("target_trl") or "",
        "total_requirements": total,
        "satisfied_requirements": satisfied_total,
        "completion": round(100 * satisfied_total / total) if total else 0,
        "evidence_total": len(data["evidence"]),
        "verified_evidence": sum(
            item["verification_status"] == "Verified" for item in data["evidence"]
        ),
        "failed_experiments": sum(item["pass_fail"] == "FAIL" for item in experiments),
        "failed_lab_tests": sum(
            item["validation_status"] == "Failed" for item in data["lab_tests"]
        ),
        "requirements": enriched,
    }


def create_chart(snapshot, chart_number):
    with CHART_LOCK:
        return _create_chart(snapshot, chart_number)


def _create_chart(snapshot, chart_number):
    data = snapshot["records"]
    dashboard = snapshot["dashboard"]
    gates = dashboard["gates"]
    levels = list(range(1, len(TRL_DEFINITIONS) + 1))
    palette = {"dark": "#34495e", "mid": "#7f8c99", "light": "#c7cdd3"}
    figure, axis = plt.subplots(figsize=(10, 4.5))
    has_data = True

    if chart_number == 1:
        satisfied = [item["satisfied"] for item in gates]
        pending = [item["pending"] for item in gates]
        has_data = sum(satisfied) + sum(pending) > 0
        if has_data:
            axis.bar(levels, satisfied, color=palette["dark"], label="Satisfied")
            axis.bar(
                levels, pending, bottom=satisfied, color=palette["light"],
                hatch="//", label="Pending",
            )
            for container in axis.containers:
                axis.bar_label(container, label_type="center", fontsize=7)
            axis.set_ylabel("Requirements")
            axis.set_xlabel("Technology Readiness Level")
            axis.set_xticks(levels, [f"TRL {level}" for level in levels])
            axis.legend(frameon=False)
    elif chart_number == 2:
        completion = [item["completion"] for item in gates]
        has_data = sum(item["requirements"] for item in gates) > 0
        if has_data:
            axis.bar(levels, completion, color=palette["mid"], label="Completion")
            target = int(dashboard["target_trl"] or 0)
            if target:
                axis.axvline(target, color=palette["dark"], linestyle="--",
                             linewidth=2, label=f"Target TRL {target}")
            axis.set_ylim(0, 110)
            axis.set_ylabel("Completion (%)")
            axis.set_xlabel("Technology Readiness Level")
            axis.set_xticks(levels, [f"TRL {level}" for level in levels])
            axis.legend(frameon=False)
            for level, value in zip(levels, completion):
                axis.text(level, value + 2, f"{value}%", ha="center", fontsize=8)
    elif chart_number == 3:
        critical_satisfied = [
            item["critical"] - item["critical_open"] for item in gates
        ]
        critical_open = [item["critical_open"] for item in gates]
        has_data = sum(item["critical"] for item in gates) > 0
        if has_data:
            axis.bar(levels, critical_satisfied, color=palette["dark"],
                     label="Satisfied")
            axis.bar(levels, critical_open, bottom=critical_satisfied,
                     color=palette["light"], hatch="//", label="Open")
            for container in axis.containers:
                axis.bar_label(container, label_type="center", fontsize=7)
            axis.set_ylabel("Critical criteria")
            axis.set_xlabel("Technology Readiness Level")
            axis.set_xticks(levels, [f"TRL {level}" for level in levels])
            axis.legend(frameon=False)
            for level, item in zip(levels, gates):
                axis.text(
                    level, item["critical"] + 0.15,
                    "Ready" if item["cumulative_open"] else "Blocked",
                    ha="center", fontsize=7,
                )
    elif chart_number == 4:
        values = [
            int(dashboard["declared_trl"] or 0),
            int(dashboard["evidence_supported_trl"] or 0),
            int(dashboard["target_trl"] or 0),
        ]
        labels = ["Declared", "Evidence-supported", "Target"]
        has_data = any(values)
        if has_data:
            bars = axis.bar(labels, values, color=[
                palette["dark"], palette["mid"], palette["light"]
            ])
            axis.set_ylim(0, 9.8)
            axis.set_ylabel("Technology Readiness Level")
            axis.set_yticks(levels, [f"TRL {level}" for level in levels])
            for bar, value in zip(bars, values):
                axis.text(
                    bar.get_x() + bar.get_width() / 2,
                    max(value, 0) + 0.15,
                    f"TRL {value}" if value else "Not set",
                    ha="center", fontsize=8,
                )
    elif chart_number == 5:
        evidence_by_requirement = {}
        for item in data["evidence"]:
            evidence_by_requirement.setdefault(item["requirement_id"], []).append(item)
        coverage = {"No evidence": [], "Unverified": [], "Verified": []}
        for level in levels:
            level_requirements = [
                item for item in data["requirements"] if int(item["trl"]) == level
            ]
            counts = Counter()
            for requirement in level_requirements:
                linked = evidence_by_requirement.get(requirement["id"], [])
                if not linked:
                    counts["No evidence"] += 1
                elif any(
                    item["verification_status"] == "Verified" for item in linked
                ):
                    counts["Verified"] += 1
                else:
                    counts["Unverified"] += 1
            for status in coverage:
                coverage[status].append(counts[status])
        has_data = sum(len(items) for items in coverage.values()) > 0
        if has_data:
            bottom = [0] * len(levels)
            for status, color, hatch in (
                ("Verified", palette["dark"], ""),
                ("Unverified", palette["mid"], ".."),
                ("No evidence", palette["light"], "//"),
            ):
                axis.bar(levels, coverage[status], bottom=bottom, color=color,
                         hatch=hatch, label=status)
                bottom = [
                    previous + current
                    for previous, current in zip(bottom, coverage[status])
                ]
            for container in axis.containers:
                axis.bar_label(container, label_type="center", fontsize=7)
            axis.set_ylabel("Requirements")
            axis.set_xlabel("Technology Readiness Level")
            axis.set_xticks(levels, [f"TRL {level}" for level in levels])
            axis.legend(frameon=False)
    elif chart_number == 6:
        category_names = {"T": "Technology", "M": "Management", "P": "Program"}
        categories = ["T", "M", "P"]
        totals = [
            sum(item["category"] == category for item in data["requirements"])
            for category in categories
        ]
        completed = [
            sum(
                item["category"] == category and bool(item.get("completed"))
                for item in data["requirements"]
            )
            for category in categories
        ]
        has_data = sum(totals) > 0
        if has_data:
            positions = list(range(len(categories)))
            width = 0.36
            total_bars = axis.bar(
                [position - width / 2 for position in positions], totals, width,
                color=palette["light"], hatch="//", label="Total",
            )
            completed_bars = axis.bar(
                [position + width / 2 for position in positions], completed, width,
                color=palette["dark"], label="Completed tick",
            )
            axis.set_xticks(
                positions, [category_names[category] for category in categories]
            )
            axis.set_ylabel("Requirements")
            axis.legend(frameon=False)
            axis.bar_label(total_bars, padding=2, fontsize=8)
            axis.bar_label(completed_bars, padding=2, fontsize=8)
    elif chart_number == 7:
        readings_by_experiment = {}
        for reading in data["readings"]:
            readings_by_experiment.setdefault(reading["experiment_id"], []).append(reading)
        experiment_results = Counter()
        for experiment in data["experiments"]:
            results = [
                reading_result(reading)["pass_fail"]
                for reading in readings_by_experiment.get(experiment["id"], [])
            ]
            result = (
                "NO READINGS" if not results
                else "FAIL" if "FAIL" in results else "PASS"
            )
            experiment_results[result] += 1
        reading_results = Counter(
            reading_result(item)["pass_fail"] for item in data["readings"]
        )
        lab_results = Counter(
            item["validation_status"] or "Unspecified"
            for item in data["lab_tests"]
        )
        has_data = bool(data["experiments"] or data["readings"] or data["lab_tests"])
        if has_data:
            figure.clear()
            axes = figure.subplots(1, 3)
            groups = [
                (axes[0], "Experiments", experiment_results,
                 ["PASS", "FAIL", "NO READINGS"]),
                (axes[1], "Readings", reading_results, ["PASS", "FAIL"]),
                (axes[2], "Lab tests", lab_results, sorted(lab_results)),
            ]
            for chart_axis, title, counts, statuses in groups:
                bars = chart_axis.bar(
                    range(len(statuses)),
                    [counts.get(status, 0) for status in statuses],
                    color=[
                        palette["dark"] if index == 0 else
                        palette["light"] if index == 1 else palette["mid"]
                        for index in range(len(statuses))
                    ],
                    hatch=["", "//", ".."][:len(statuses)],
                )
                chart_axis.bar_label(bars, padding=2, fontsize=8)
                chart_axis.set_title(title)
                chart_axis.set_ylabel("Records")
                chart_axis.set_xticks(
                    range(len(statuses)), statuses, rotation=25, ha="right",
                    fontsize=8,
                )
    elif chart_number == 8:
        issues = Counter()
        closed_statuses = {
            "closed", "resolved", "complete", "completed", "verified", "fixed"
        }
        for item in data["engineering"]:
            status = str(item.get("issue_status") or item.get("activity_status") or "")
            normalized = status.strip().casefold()
            issues[
                "Closed" if normalized in closed_statuses
                or normalized.startswith(("closed ", "resolved ", "completed "))
                else "Open"
            ] += 1
        has_data = bool(data["engineering"])
        if has_data:
            bars = axis.bar(
                ["Open", "Closed"],
                [issues["Open"], issues["Closed"]],
                color=[palette["light"], palette["dark"]],
                hatch=["//", ""],
            )
            axis.set_ylabel("Engineering issues")
            axis.bar_label(bars, padding=3)
    else:
        plt.close(figure)
        raise ValueError(f"Unknown chart number: {chart_number}")

    if chart_number != 7:
        axis.set_title(CHART_TITLES[chart_number - 1])
        axis.spines[["top", "right"]].set_visible(False)
        axis.grid(axis="y", color="#e7eaed", linewidth=0.7)
        axis.set_axisbelow(True)
    elif has_data:
        figure.suptitle(CHART_TITLES[chart_number - 1])
        for chart_axis in figure.axes:
            chart_axis.spines[["top", "right"]].set_visible(False)
            chart_axis.grid(axis="y", color="#e7eaed", linewidth=0.7)
            chart_axis.set_axisbelow(True)
    if not has_data:
        axis.clear()
        axis.axis("off")
        axis.text(
            0.5, 0.52, "No data yet", ha="center", va="center",
            fontsize=18, color=palette["mid"],
        )
        axis.text(
            0.5, 0.43, CHART_TITLES[chart_number - 1],
            ha="center", va="center", fontsize=10, color=palette["dark"],
        )
    output = BytesIO()
    figure.savefig(output, format="png", dpi=200, bbox_inches="tight")
    plt.close(figure)
    return output.getvalue()


def chart_caption(chart_number):
    return f"Figure {chart_number}. {CHART_CAPTIONS[chart_number - 1]}"


def report_section_text(snapshot, section):
    project = snapshot["project"]
    records_data = snapshot["records"]
    dashboard = snapshot["dashboard"]
    title = section["title"]
    trl_match = re.match(r"^TRL (\d+)", title)
    if title == "Executive Summary":
        return (
            f"Project: {project.get('title') or 'Not configured'}. "
            f"Declared TRL: {dashboard['declared_trl'] or 'not declared'}. "
            f"Evidence-supported TRL: {dashboard['evidence_supported_trl']}. "
            f"Target TRL: {dashboard['target_trl'] or 'not set'}. "
            f"Requirements satisfied: {dashboard['satisfied_requirements']} of "
            f"{dashboard['total_requirements']} applicable requirements. "
            "Completion is informational and does not award a TRL."
        )
    if trl_match:
        trl = int(trl_match.group(1))
        requirements = [
            item for item in dashboard["requirements"] if int(item["trl"]) == trl
        ]
        if not requirements:
            return f"No requirements are recorded for TRL {trl}."
        return "\n".join(
            f"{item['id']} | {item['category']} | "
            f"{'Critical' if item['critical'] == 'Y' else 'Non-critical'} | "
            f"{item['assessment_state']} | {item['criterion']}"
            + (
                f" | Reviewer: {item['reviewer_comments']}"
                if item.get("reviewer_comments") else ""
            )
            for item in requirements
        )
    if title == "Project Background":
        return project.get("description") or "No project background has been entered."
    if title == "Technology Description":
        return (
            project.get("technology_name") or project.get("proposed_solution")
            or "No technology description has been entered."
        )
    if title == "Problem Statement":
        return project.get("problem_statement") or "No problem statement has been entered."
    if title == "Research and Scientific Foundation":
        items = records_data["research"]
        return "\n".join(
            f"{item['id']} — {item['title']}: {item['detail']} Source: {item['source']}"
            for item in items
        ) or "No research records have been entered."
    if title == "Research and Development Activities":
        return (
            f"Research records: {len(records_data['research'])}; "
            f"engineering records: {len(records_data['engineering'])}; "
            f"experiments: {len(records_data['experiments'])}."
        )
    if title == "Engineering Solutions":
        items = records_data["engineering"]
        return "\n".join(
            f"{item['id']} ({item['issue_status']}): {item['problem']} "
            f"Solution: {item['solution']}"
            for item in items
        ) or "No engineering records have been entered."
    if title == "Experimental Methodology":
        items = records_data["experiments"]
        return "\n".join(
            f"{item['id']} — {item['title']}: {item['objective']} "
            f"Status: {item['activity_status']}"
            for item in items
        ) or "No experiments have been entered."
    if title == "Laboratory Results":
        items = records_data["lab_tests"]
        return "\n".join(
            f"{item['id']} — {item['methodology']}: "
            f"{item['validation_status']}. Results: {item['results']}"
            for item in items
        ) or "No laboratory tests have been entered."
    if title == "Technical Analysis":
        return (
            f"{dashboard['satisfied_requirements']} of "
            f"{dashboard['total_requirements']} applicable requirements are satisfied "
            f"({dashboard['completion']}%). This percentage is descriptive only and "
            "does not award or infer a TRL."
        )
    if title == "Validation and Verification":
        items = records_data["lab_tests"]
        return "\n".join(
            f"{item['id']}: {item['validation_status']}; reviewer {item['reviewer']}"
            for item in items
        ) or "No validation records have been entered."
    if title == "Evidence Register":
        items = records_data["evidence"]
        return "\n".join(
            f"{item['id']} — {item['title']} ({item['verification_status']}), "
            f"linked to {item['requirement_id']}; {item['file_location']}"
            for item in items
        ) or "No evidence records have been entered."
    if title == "Limitations and Technical Challenges":
        return "\n".join(
            item["challenges"] for item in records_data["engineering"]
            if item.get("challenges")
        ) or "No technical challenges have been recorded."
    if title in {"Conclusion", "Recommendations and Future Work"}:
        return project.get("objectives") or "No project objectives or recommendations entered."
    if title == "References and Appendices":
        sources = [
            item["source"] for item in records_data["research"] if item.get("source")
        ]
        return "\n".join(sources) or "No references have been recorded."
    if title == "TRL Assessment Methodology":
        return (
            "A requirement is satisfied only when the reviewer decision is Met and at "
            "least one linked evidence record is Verified. Formal review readiness is "
            "a cumulative critical-criteria gate across the current and all lower TRLs. "
            "Completion percentages and ticks never award a TRL."
        )
    return "No additional information has been entered."


def selected_report_sections(snapshot):
    return [
        item for item in snapshot["report_sections"]
        if item["included"] or item["title"].startswith("TRL ")
    ]


def section_chart_number(title):
    return {
        "Engineering Solutions": 8,
        "Laboratory Results": 7,
        "Technical Analysis": 6,
        "Evidence Register": 5,
    }.get(title)


def build_report_docx(snapshot, label=""):
    charts = [create_chart(snapshot, number) for number in range(1, 9)]
    document = Document()
    heading = "TRL Management System Assessment Report"
    if label:
        heading = f"{label} — {heading}"
    document.add_heading(heading, 0)
    document.add_paragraph(
        f"Generated {datetime.now().astimezone().strftime('%Y-%m-%d %H:%M %Z')} | "
        f"Project {snapshot['project'].get('project_id') or '—'}"
    )
    document.add_paragraph(
        "Standard criteria are immutable. Requirements are satisfied only by a Met "
        "reviewer decision plus verified linked evidence; TRL readiness is cumulative."
    )
    document.add_heading("Visual Summary", level=1)
    for chart_number in range(1, 5):
        document.add_picture(
            BytesIO(charts[chart_number - 1]), width=Inches(6.1)
        )
        document.add_paragraph(
            chart_caption(chart_number),
            style="Caption",
        )
    for section in selected_report_sections(snapshot):
        document.add_heading(section["title"], level=1)
        document.add_paragraph(report_section_text(snapshot, section))
        chart_number = section_chart_number(section["title"])
        if chart_number:
            document.add_picture(BytesIO(charts[chart_number - 1]), width=Inches(6.1))
            document.add_paragraph(chart_caption(chart_number), style="Caption")
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def build_report_pdf(snapshot, label=""):
    charts = [create_chart(snapshot, number) for number in range(1, 9)]
    output = BytesIO()
    document = SimpleDocTemplate(
        output, pagesize=letter, rightMargin=0.65 * inch,
        leftMargin=0.65 * inch, topMargin=0.6 * inch, bottomMargin=0.6 * inch,
    )
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="ReportTitle", parent=styles["Title"], alignment=TA_CENTER,
        textColor=colors.HexColor("#34495e"),
    ))
    styles.add(ParagraphStyle(
        name="CaptionSmall", parent=styles["BodyText"], fontSize=8, leading=10,
    ))
    title = "TRL Management System Assessment Report"
    if label:
        title = f"{label} — {title}"
    story = [
        Paragraph(xml_escape(title), styles["ReportTitle"]),
        Spacer(1, 8),
        Paragraph(
            xml_escape(
                f"Generated {datetime.now().astimezone().strftime('%Y-%m-%d %H:%M %Z')} | "
                f"Project {snapshot['project'].get('project_id') or '—'}"
            ),
            styles["BodyText"],
        ),
        Spacer(1, 8),
        Paragraph(
            "Standard criteria are immutable. Requirements are satisfied only by a Met "
            "reviewer decision plus verified linked evidence; TRL readiness is cumulative.",
            styles["BodyText"],
        ),
        Paragraph("Visual Summary", styles["Heading1"]),
    ]

    def append_chart(chart_number):
        image = PDFImage(BytesIO(charts[chart_number - 1]))
        max_width = 7.1 * inch
        max_height = 4.1 * inch
        scale = min(max_width / image.imageWidth, max_height / image.imageHeight)
        image.drawWidth = image.imageWidth * scale
        image.drawHeight = image.imageHeight * scale
        story.append(image)
        story.append(Paragraph(
            xml_escape(chart_caption(chart_number)), styles["CaptionSmall"]
        ))
        story.append(Spacer(1, 8))

    for chart_number in range(1, 5):
        append_chart(chart_number)
    for section in selected_report_sections(snapshot):
        story.append(Paragraph(xml_escape(section["title"]), styles["Heading1"]))
        text = report_section_text(snapshot, section)
        safe_text = xml_escape(text).replace("\n", "<br/>")
        story.append(Paragraph(safe_text, styles["BodyText"]))
        story.append(Spacer(1, 6))
        chart_number = section_chart_number(section["title"])
        if chart_number:
            append_chart(chart_number)
    document.build(story)
    return output.getvalue()


def report_snapshot(con):
    integrity = verify_standard_requirements(con)
    if not integrity["valid"]:
        raise APIError(
            409,
            "Report generation is blocked because standard requirements are inconsistent. "
            "Restore standard requirements from the master before retrying. "
            + " ".join(integrity["errors"]),
        )
    return state(con)


def audit(con, entity, record_id, action, summary, details=None):
    con.execute(
        """INSERT INTO audit_log
        (entity, record_id, action, changed_at, summary, details)
        VALUES (?, ?, ?, ?, ?, ?)""",
        (entity, str(record_id), action, datetime.now().astimezone().isoformat(timespec="seconds"),
         summary, json.dumps(details or {}, ensure_ascii=False)),
    )


def next_id(con, collection):
    prefix = PREFIXES[collection]
    rows = con.execute(
        f"SELECT id FROM {collection} WHERE id LIKE ?", (prefix + "-%",)
    ).fetchall()
    highest = 0
    for row in rows:
        match = re.fullmatch(re.escape(prefix) + r"-(\d+)", row["id"])
        if match:
            highest = max(highest, int(match.group(1)))
    width = max(3, len(str(highest + 1)))
    return f"{prefix}-{highest + 1:0{width}d}"


def normalize_record(collection, supplied, old=None):
    schema = SCHEMAS[collection]
    allowed = set(schema["fields"])
    if not isinstance(supplied, dict) or set(supplied) - allowed:
        raise APIError(400, "Record contains unsupported fields.")
    result = dict(old or {})
    for field in allowed:
        if field in supplied:
            value = supplied[field]
            if collection == "requirements" and field == "completed":
                if isinstance(value, bool):
                    result[field] = int(value)
                elif str(value).strip().lower() in {"1", "true", "yes"}:
                    result[field] = 1
                elif str(value).strip().lower() in {"0", "false", "no", ""}:
                    result[field] = 0
                else:
                    raise APIError(400, "Completed must be true or false.")
            else:
                result[field] = "" if value is None else str(value).strip()
    result.setdefault("id", "")
    if collection == "requirements":
        result.setdefault("completed", 0)
    enum_fields = {
        "requirements": {
            "category": "category", "critical": "critical",
            "reviewer_decision": "reviewer_decision",
            "activity_status": "activity_status",
            "verification_method": "verification_method",
        },
        "research": {"category": "research_category", "activity_status": "activity_status"},
        "experiments": {"activity_status": "activity_status"},
        "readings": {"qualitative_result": "qualitative_result"},
        "engineering": {"issue_status": "issue_status", "activity_status": "activity_status"},
        "lab_tests": {"validation_status": "validation_status"},
        "evidence": {"category": "category_evidence", "verification_status": "verification_status"},
    }
    for field, enum_name in enum_fields[collection].items():
        value = result.get(field, "")
        if value and value not in ENUMS[enum_name]:
            raise APIError(400, f"Choose a valid {field.replace('_', ' ')}.")
    if collection == "requirements":
        if not result.get("criterion"):
            raise APIError(400, "Requirement criterion is required.")
        if result.get("trl") not in VALID_TRL_VALUES:
            raise APIError(400, "TRL must be between 1 and 9.")
        if not result.get("category") or not result.get("critical") or not result.get("reviewer_decision"):
            raise APIError(400, "Requirement category, criticality, and reviewer decision are required.")
    else:
        if not result.get("id"):
            result["id"] = None
        if result.get("trl") and result["trl"] not in VALID_TRL_VALUES:
            raise APIError(400, "TRL must be between 1 and 9.")
        if collection == "readings" and not result.get("experiment_id"):
            raise APIError(400, "An experiment is required for each reading.")
        if collection == "evidence" and not result.get("requirement_id"):
            raise APIError(400, "A requirement is required for each evidence record.")
        for field in ("expected", "actual", "tolerance"):
            if result.get(field):
                as_number(result[field], field.title())
        if result.get("tolerance") and float(result["tolerance"]) < 0:
            raise APIError(400, "Tolerance cannot be negative.")
    return result


def validate_references(con, collection, record):
    for field in ("requirement_id", "experiment_id", "evidence_id"):
        if not record.get(field):
            record[field] = None
    requirement_id = record.get("requirement_id")
    if requirement_id and not con.execute(
        "SELECT 1 FROM requirements WHERE id = ?", (requirement_id,)
    ).fetchone():
        raise APIError(400, f"Unknown requirement ID: {requirement_id}")
    experiment_id = record.get("experiment_id")
    if experiment_id and not con.execute(
        "SELECT 1 FROM experiments WHERE id = ?", (experiment_id,)
    ).fetchone():
        raise APIError(400, f"Unknown experiment ID: {experiment_id}")
    evidence_id = record.get("evidence_id")
    if evidence_id and not con.execute(
        "SELECT 1 FROM evidence WHERE id = ?", (evidence_id,)
    ).fetchone():
        raise APIError(400, f"Unknown evidence ID: {evidence_id}")
    linked_record_id = record.get("linked_record_id")
    if collection == "evidence" and linked_record_id:
        found = con.execute(
            "SELECT 1 FROM experiments WHERE id = ? UNION SELECT 1 FROM lab_tests WHERE id = ?",
            (linked_record_id, linked_record_id),
        ).fetchone()
        if not found:
            raise APIError(400, f"Unknown linked experiment or test ID: {linked_record_id}")
    if collection == "readings" and experiment_id:
        trl = con.execute(
            "SELECT trl FROM experiments WHERE id = ?", (experiment_id,)
        ).fetchone()["trl"]
        record["trl"] = str(trl or "")
    if collection == "evidence" and requirement_id:
        trl = con.execute(
            "SELECT trl FROM requirements WHERE id = ?", (requirement_id,)
        ).fetchone()["trl"]
        record["trl"] = str(trl)


def save_record(con, collection, record_id, body, method):
    if collection not in SCHEMAS:
        raise APIError(404, "Unknown record collection.")
    schema = SCHEMAS[collection]
    id_field = schema["id"]
    old_row = con.execute(
        f"SELECT * FROM {collection} WHERE {id_field} = ?", (record_id,)
    ).fetchone() if method == "PUT" else None
    if method == "PUT" and not old_row:
        raise APIError(404, "Record not found.")
    old = dict(old_row) if old_row else None
    if collection == "requirements" and old:
        if old.get("is_standard"):
            raise APIError(
                403,
                "Standard requirements are locked. Use the progress endpoint for permitted fields.",
            )
        if old.get("owner") != LOCAL_OWNER:
            raise APIError(403, "Only the owner can edit this custom requirement.")
    record = normalize_record(collection, body, old)
    if method == "POST":
        record[id_field] = record.get(id_field) or next_id(con, collection)
        if collection == "requirements":
            try:
                standard_ids = {row["id"] for row in load_standard_master()}
            except (OSError, json.JSONDecodeError, TypeError, ValueError) as exc:
                raise APIError(500, f"Standard requirement master is unavailable: {exc}")
            if record[id_field] in standard_ids:
                raise APIError(403, "Standard requirement IDs are reserved for the master criteria.")
        if con.execute(f"SELECT 1 FROM {collection} WHERE id = ?", (record[id_field],)).fetchone():
            raise APIError(409, f"Record ID already exists: {record[id_field]}")
    elif record_id != record.get(id_field):
        raise APIError(400, "Record IDs cannot be changed.")
    validate_references(con, collection, record)
    fields = schema["fields"]
    values = [record.get(field, "") for field in fields]
    if method == "POST":
        if collection == "requirements":
            fields = fields + [
                "trl_definition", "is_standard", "standard_order", "owner",
            ]
            values = values + [
                TRL_DEFINITIONS[int(record["trl"])], 0, None, LOCAL_OWNER,
            ]
        placeholders = ", ".join("?" for _ in fields)
        columns = ", ".join(fields)
        con.execute(f"INSERT INTO {collection} ({columns}) VALUES ({placeholders})", values)
        action = "created"
    else:
        assignments = ", ".join(f"{field} = ?" for field in fields if field != id_field)
        update_values = [record.get(field, "") for field in fields if field != id_field]
        con.execute(
            f"UPDATE {collection} SET {assignments} WHERE {id_field} = ?",
            update_values + [record_id],
        )
        action = "updated"
    audit(con, collection, record[id_field], action, f"{collection} {action}", record)
    return record


def update_requirement_progress(con, requirement_id, body):
    row = con.execute(
        "SELECT * FROM requirements WHERE id=?", (requirement_id,)
    ).fetchone()
    if not row:
        raise APIError(404, "Requirement not found.")
    old = dict(row)
    if not old["is_standard"] and old["owner"] != LOCAL_OWNER:
        raise APIError(403, "Only the owner can update this custom requirement.")
    if not isinstance(body, dict):
        raise APIError(400, "Requirement progress must be an object.")
    unsupported = set(body) - set(REQUIREMENT_PROGRESS_FIELDS)
    if unsupported:
        if set(body) & set(STANDARD_FIXED_FIELDS):
            raise APIError(403, "Fixed fields on standard requirements cannot be changed.")
        raise APIError(400, "Requirement progress contains unsupported fields.")

    updates = {}
    for field, value in body.items():
        if field == "completed":
            if isinstance(value, bool):
                updates[field] = int(value)
            elif str(value).strip().lower() in {"1", "true", "yes"}:
                updates[field] = 1
            elif str(value).strip().lower() in {"0", "false", "no"}:
                updates[field] = 0
            else:
                raise APIError(400, "Completed must be true or false.")
        else:
            normalized = "" if value is None else str(value).strip()
            enum_name = {
                "reviewer_decision": "reviewer_decision",
                "verification_method": "verification_method",
            }.get(field)
            if enum_name and normalized and normalized not in ENUMS[enum_name]:
                raise APIError(400, f"Choose a valid {field.replace('_', ' ')}.")
            updates[field] = normalized
    if not updates:
        raise APIError(400, "At least one progress field is required.")
    updates = {
        field: value for field, value in updates.items()
        if old.get(field) != value
    }
    if not updates:
        return old

    assignments = ", ".join(f"{field}=?" for field in updates)
    con.execute(
        f"UPDATE requirements SET {assignments} WHERE id=?",
        [*updates.values(), requirement_id],
    )
    completed_changed = (
        "completed" in updates and updates["completed"] != old["completed"]
    )
    if completed_changed and not old["is_standard"]:
        new_value = updates["completed"]
        audit(
            con, "requirements", requirement_id,
            "completed" if new_value else "uncompleted",
            f"Completed tick: {old['completed']} -> {new_value}",
            {"user": LOCAL_OWNER, "old": old["completed"], "new": new_value},
        )
    if any(field != "completed" for field in updates):
        audit(
            con, "requirements", requirement_id, "progress updated",
            "Requirement progress updated", {"user": LOCAL_OWNER, "fields": list(updates)},
        )
    updated = con.execute(
        "SELECT * FROM requirements WHERE id=?", (requirement_id,)
    ).fetchone()
    return dict(updated)


def project_update(con, body):
    if not isinstance(body, dict) or set(body) - set(PROJECT_FIELDS):
        raise APIError(400, "Project contains unsupported fields.")
    old = dict(con.execute("SELECT * FROM project WHERE id = 1").fetchone())
    record = {field: str(body.get(field, old[field]) or "").strip() for field in PROJECT_FIELDS}
    for field in ("current_trl", "target_trl"):
        if record[field] and record[field] not in VALID_TRL_VALUES:
            raise APIError(400, f"{field.replace('_', ' ').title()} must be between 1 and 9.")
    columns = ", ".join(f"{field} = ?" for field in PROJECT_FIELDS)
    con.execute(
        f"UPDATE project SET {columns} WHERE id = 1",
        [record[field] for field in PROJECT_FIELDS],
    )
    audit(con, "project", "1", "updated", "Project details updated", record)
    return record


def delete_record(con, collection, record_id):
    if collection not in SCHEMAS:
        raise APIError(404, "Unknown record collection.")
    row = con.execute(f"SELECT * FROM {collection} WHERE id = ?", (record_id,)).fetchone()
    if not row:
        raise APIError(404, "Record not found.")
    if collection == "requirements":
        if row["is_standard"]:
            raise APIError(403, "Standard requirements cannot be deleted.")
        if row["owner"] != LOCAL_OWNER:
            raise APIError(403, "Only the owner can delete this custom requirement.")
    try:
        con.execute(f"DELETE FROM {collection} WHERE id = ?", (record_id,))
    except sqlite3.IntegrityError:
        raise APIError(409, "This record is linked to other records and cannot be deleted.")
    audit(con, collection, record_id, "deleted", f"{collection} record deleted", dict(row))


def workbook_rows(ws, start_row, fields, id_prefix):
    output = []
    for row_number in range(start_row, ws.max_row + 1):
        values = [ws.cell(row_number, col).value for col in range(1, len(fields) + 1)]
        if not any(value is not None and value != "" for value in values[1:]):
            continue
        record = {}
        for index, field in enumerate(fields):
            value = values[index]
            if field == "id" and (value is None or str(value).startswith("=")):
                value = f"{id_prefix}-{row_number - start_row + 1:03d}"
            if isinstance(value, datetime):
                value = value.date().isoformat()
            record[field] = "" if value is None else str(value)
        output.append(record)
    return output


def import_workbook(payload):
    try:
        workbook = load_workbook(BytesIO(payload), data_only=True, read_only=False)
    except Exception as exc:
        raise APIError(400, f"Could not read workbook: {exc}")
    required = {"Project", "Requirements", "Research", "Experiments", "Readings",
                "Engineering", "LabTests", "Evidence", "Report"}
    if not required.issubset(set(workbook.sheetnames)):
        raise APIError(400, "Workbook is missing one or more required sheets.")
    project_ws = workbook["Project"]
    project_values = [project_ws.cell(row, 2).value for row in range(5, 19)]
    project = dict(zip(PROJECT_FIELDS, [
        "" if value is None else str(value) for value in project_values
    ]))
    # Requirements has calculated columns C and O:U; column V stores Completed.
    requirements = []
    ws = workbook["Requirements"]
    for row_number in range(5, ws.max_row + 1):
        values = [ws.cell(row_number, col).value for col in range(1, 23)]
        if not values[0]:
            continue
        requirement = dict(zip(SCHEMAS["requirements"]["fields"], [
            str(values[0]), str(values[1] or ""), str(values[3] or ""),
            str(values[4] or ""), str(values[5] or ""), str(values[6] or ""),
            str(values[7] or ""), str(values[8] or ""), str(values[9] or ""),
            str(values[10] or ""), str(values[11] or "Not Started"),
            str(values[12] or "Pending"), str(values[13] or ""),
            values[21] if values[21] is not None else 0,
        ]))
        requirement["trl_definition"] = str(values[2] or "")
        requirements.append(requirement)
    layouts = {
        "research": ("Research", ["id", "trl", "category", "title", "detail", "source",
                                   "requirement_id", "activity_status"], "RS"),
        "experiments": ("Experiments", ["id", "trl", "requirement_id", "title", "date",
                                         "objective", "equipment", "calibration",
                                         "activity_status", "observations", "deviations",
                                         "results", "remarks"], "EXP"),
        "readings": ("Readings", ["experiment_id", "trl", "parameter", "expected", "actual",
                                   "units", "tolerance", "qualitative_result", "deviation",
                                   "pass_fail", "observations", "remarks"], "RD"),
        "engineering": ("Engineering", SCHEMAS["engineering"]["fields"], "ENG"),
        "lab_tests": ("LabTests", SCHEMAS["lab_tests"]["fields"], "LT"),
        "evidence": ("Evidence", SCHEMAS["evidence"]["fields"], "EV"),
    }
    imported = {"requirements": requirements}
    report_ws = workbook["Report"]
    included_by_title = {
        str(report_ws.cell(row_number, 2).value): (
            str(report_ws.cell(row_number, 6).value or "Y").upper() != "N"
        )
        for row_number in range(5, report_ws.max_row + 1)
        if report_ws.cell(row_number, 2).value
    }
    report_sections = [
        {"id": index, "included": included_by_title.get(title, True)}
        for index, title in enumerate(REPORT_SECTIONS, start=1)
    ]
    for collection, (sheet, fields, prefix) in layouts.items():
        ws = workbook[sheet]
        if collection == "readings":
            # The workbook does not assign reading IDs; stable IDs are assigned on import.
            rows = []
            for row_number in range(5, ws.max_row + 1):
                values = [ws.cell(row_number, col).value for col in range(1, 13)]
                if not any(value is not None and value != "" for value in values):
                    continue
                row = {
                    "experiment_id": str(values[0] or ""),
                    "trl": str(values[1] or ""),
                    "parameter": str(values[2] or ""),
                    "expected": "" if values[3] is None else str(values[3]),
                    "actual": "" if values[4] is None else str(values[4]),
                    "units": str(values[5] or ""),
                    "tolerance": "" if values[6] is None else str(values[6]),
                    "qualitative_result": str(values[7] or ""),
                    "observations": str(values[10] or ""),
                    "remarks": str(values[11] or ""),
                }
                row["id"] = f"RD-{len(rows) + 1:03d}"
                rows.append(row)
            imported[collection] = rows
        else:
            imported[collection] = workbook_rows(ws, 5, fields, prefix)
    workbook.close()
    return project, imported, report_sections


def validate_import(imported):
    ids_by_collection = {}
    for collection, rows in imported.items():
        if collection not in SCHEMAS or not isinstance(rows, list):
            raise APIError(400, "Backup contains an invalid record collection.")
        if any(not isinstance(row, dict) for row in rows):
            raise APIError(400, f"Backup contains an invalid record in {collection}.")
        if any(not isinstance(row.get("id"), str) or not row["id"].strip() for row in rows):
            raise APIError(400, f"Every {collection} record must have an ID.")
        ids = [row["id"] for row in rows]
        if len(ids) != len(set(ids)):
            raise APIError(400, f"Workbook has duplicate IDs in {collection}.")
        ids_by_collection[collection] = set(ids)
    requirement_ids = ids_by_collection.get("requirements", set())
    experiment_ids = ids_by_collection.get("experiments", set())
    lab_test_ids = ids_by_collection.get("lab_tests", set())
    evidence_ids = ids_by_collection.get("evidence", set())
    for collection, rows in imported.items():
        for row in rows:
            if row.get("requirement_id") and row["requirement_id"] not in requirement_ids:
                raise APIError(400, f"{collection} references unknown requirement {row['requirement_id']}.")
            if row.get("experiment_id") and row["experiment_id"] not in experiment_ids:
                raise APIError(400, f"Reading references unknown experiment {row['experiment_id']}.")
            if row.get("evidence_id") and row["evidence_id"] not in evidence_ids:
                raise APIError(400, f"Lab test references unknown evidence {row['evidence_id']}.")
            if row.get("linked_record_id") and row["linked_record_id"] not in experiment_ids | lab_test_ids:
                raise APIError(400, f"Evidence references unknown experiment or test {row['linked_record_id']}.")


def replace_imported_data(con, project, imported, report_sections):
    validate_import(imported)
    master = {row["id"]: row for row in load_standard_master()}
    for collection in (
        "lab_tests", "evidence", "readings", "experiments", "engineering", "research"
    ):
        con.execute(f"DELETE FROM {collection}")
    con.execute("DELETE FROM requirements WHERE is_standard=0")
    project_update(con, project)

    for record in imported.get("requirements", []):
        requirement_id = record["id"]
        if requirement_id in master:
            expected = master[requirement_id]
            for field in (
                "trl", "trl_definition", "category", "criterion",
                "critical", "evidence_required",
            ):
                expected_value = expected[field]
                actual = record.get(field, expected_value)
                if field == "trl":
                    try:
                        matches = int(actual) == int(expected_value)
                    except (TypeError, ValueError):
                        matches = False
                else:
                    matches = str(actual).strip() == str(expected_value).strip()
                if not matches:
                    raise APIError(
                        403,
                        f"Fixed field {field.replace('_', ' ')} for standard "
                        f"requirement {requirement_id} does not match the master.",
                    )
            existing = con.execute(
                "SELECT * FROM requirements WHERE id=?", (requirement_id,)
            ).fetchone()
            if not existing:
                raise APIError(
                    409,
                    f"Standard requirement {requirement_id} is missing; restore it from the master first.",
                )
            progress = {
                field: record[field]
                for field in REQUIREMENT_PROGRESS_FIELDS
                if field in record
            }
            if progress:
                update_requirement_progress(con, requirement_id, progress)
            continue

        custom_record = {
            field: record[field]
            for field in SCHEMAS["requirements"]["fields"]
            if field in record
        }
        normalized = normalize_record("requirements", custom_record)
        validate_references(con, "requirements", normalized)
        save_record(con, "requirements", requirement_id, normalized, "POST")

    for collection, rows in imported.items():
        if collection == "requirements":
            continue
        for row in rows:
            normalized = normalize_record(collection, row)
            validate_references(con, collection, normalized)
            fields = SCHEMAS[collection]["fields"]
            values = [normalized.get(field, "") for field in fields]
            con.execute(
                f"INSERT INTO {collection} ({', '.join(fields)}) "
                f"VALUES ({', '.join('?' for _ in fields)})",
                values,
            )

    for section in report_sections or []:
        title = section.get("title")
        if not title:
            row = con.execute(
                "SELECT title FROM report_sections WHERE id=?",
                (section["id"],),
            ).fetchone()
            title = row["title"] if row else ""
        included = 1 if title.startswith("TRL ") else (
            1 if section["included"] else 0
        )
        if section.get("title"):
            con.execute(
                "UPDATE report_sections SET included = ? WHERE title = ?",
                (included, section["title"]),
            )
        else:
            con.execute(
                "UPDATE report_sections SET included = ? WHERE id = ?",
                (included, section["id"]),
            )
    integrity = verify_standard_requirements(con)
    if not integrity["valid"]:
        raise APIError(
            409,
            "Workbook import did not preserve standard requirements: "
            + " ".join(integrity["errors"]),
        )
    audit(
        con, "workbook", "all", "imported", "Workbook data imported",
        {name: len(rows) for name, rows in imported.items()},
    )


def replace_from_workbook(con, project, imported, report_sections=None):
    report_sections = report_sections or [
        {"id": index, "included": True}
        for index in range(1, len(REPORT_SECTIONS) + 1)
    ]
    replace_imported_data(con, project, imported, report_sections)


def workbook_export():
    if not SOURCE_WORKBOOK.exists():
        raise APIError(500, "Source workbook template is missing.")
    with connect() as con:
        integrity = verify_standard_requirements(con)
        if not integrity["valid"]:
            raise APIError(
                409,
                "Workbook export is blocked because standard requirements are inconsistent: "
                + " ".join(integrity["errors"]),
            )
        data = {name: records(con, name) for name in SCHEMAS}
        project = dict(con.execute("SELECT * FROM project WHERE id = 1").fetchone())
        sections = [dict(row) for row in con.execute(
            "SELECT id, included FROM report_sections ORDER BY id"
        )]
        audit_entries = [dict(row) for row in con.execute(
            "SELECT * FROM audit_log ORDER BY id"
        )]
    workbook = load_workbook(SOURCE_WORKBOOK)
    project_ws = workbook["Project"]
    for row, field in enumerate(PROJECT_FIELDS, start=5):
        project_ws.cell(row=row, column=2, value=project.get(field, ""))
    requirement_ws = workbook["Requirements"]
    for row_number in range(5, requirement_ws.max_row + 1):
        for column in [1, 2] + list(range(4, 15)) + [22]:
            requirement_ws.cell(row=row_number, column=column, value=None)
    req_fields = SCHEMAS["requirements"]["fields"]
    req_columns = [1, 2, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 22]
    for index, record in enumerate(data["requirements"], start=5):
        for field, column in zip(req_fields, req_columns):
            value = record.get(field)
            requirement_ws.cell(
                index, column,
                bool(value) if field == "completed" else value,
            )
    requirement_ws.cell(4, 22, "Completed")
    requirement_ws.column_dimensions["V"].width = 13
    table = requirement_ws.tables["tblRequirements"]
    table.ref = f"A4:V{requirement_ws.max_row}"
    table.autoFilter.ref = table.ref
    table.tableColumns.append(
        TableColumn(id=len(table.tableColumns) + 1, name="Completed")
    )
    completed_validation = DataValidation(
        type="list", formula1='"TRUE,FALSE"', allow_blank=True
    )
    requirement_ws.add_data_validation(completed_validation)
    completed_validation.add(f"V5:V{requirement_ws.max_row}")
    sheet_fields = {
        "Research": ("research", [1, 2, 3, 4, 5, 6, 7, 8], [2, 3, 4, 5, 6, 7, 8]),
        "Experiments": ("experiments", list(range(1, 14)), list(range(2, 14))),
        "Engineering": ("engineering", list(range(1, 18)), list(range(2, 18))),
        "LabTests": ("lab_tests", list(range(1, 18)), list(range(2, 18))),
        "Evidence": ("evidence", list(range(1, 14)), [1, 2] + list(range(4, 14))),
    }
    for sheet_name, (collection, columns, clear_columns) in sheet_fields.items():
        ws = workbook[sheet_name]
        for row_number in range(5, ws.max_row + 1):
            for column in clear_columns:
                ws.cell(row_number, column, None)
        for index, record in enumerate(data[collection], start=5):
            for field, column in zip(SCHEMAS[collection]["fields"], columns):
                if sheet_name == "Evidence" and column == 3:
                    continue
                ws.cell(index, column, record.get(field))
    reading_ws = workbook["Readings"]
    reading_input_columns = [1, 3, 4, 5, 6, 7, 8, 11, 12]
    for row_number in range(5, reading_ws.max_row + 1):
        for column in reading_input_columns:
            reading_ws.cell(row_number, column, None)
    for index, record in enumerate(data["readings"], start=5):
        values = {
            1: record["experiment_id"],
            3: record.get("parameter"),
            4: record.get("expected"),
            5: record.get("actual"),
            6: record.get("units"),
            7: record.get("tolerance"),
            8: record.get("qualitative_result"),
            11: record.get("observations"),
            12: record.get("remarks"),
        }
        for column, value in values.items():
            reading_ws.cell(index, column, value)
    report_ws = workbook["Report"]
    extend_report_sheet(report_ws, len(data["requirements"]))
    for section in sections:
        report_ws.cell(row=int(section["id"]) + 4, column=6,
                       value="Y" if section["included"] else "N")
    config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    protection_password = config.get("sheet_protection_password")
    if not protection_password:
        raise APIError(500, "Workbook protection password is missing from config.json.")
    requirement_ws.protection.sheet = True
    requirement_ws.protection.set_password(protection_password)
    requirement_ws.protection.insertRows = True
    requirement_ws.protection.deleteRows = True
    requirement_ws.protection.sort = True
    for row_number in range(1, requirement_ws.max_row + 1):
        for column in range(1, 23):
            requirement_ws.cell(row_number, column).protection = Protection(locked=True)
    for row_number in range(5, requirement_ws.max_row + 1):
        for column in [8, 9, 10, 11, 13, 14, 22]:
            requirement_ws.cell(row_number, column).protection = Protection(locked=False)
    change_ws = workbook["ChangeLog"]
    for row_number in range(5, change_ws.max_row + 1):
        for column in range(1, 9):
            change_ws.cell(row_number, column, None)
    for row_number, entry in enumerate(audit_entries[-100:], start=5):
        details = json.loads(entry["details"] or "{}")
        values = [
            f"v{row_number - 4}", entry["changed_at"],
            details.get("user", LOCAL_OWNER),
            entry["entity"], entry["summary"], "", entry["details"], "Pending",
        ]
        for column, value in enumerate(values, start=1):
            change_ws.cell(row_number, column, value)
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def extend_report_sheet(report_ws, requirement_count):
    report_ws.insert_rows(14, amount=6)
    for row_number in range(14, 20):
        source_row = 13
        report_ws.row_dimensions[row_number].height = report_ws.row_dimensions[source_row].height
        for column in range(1, 8):
            source = report_ws.cell(source_row, column)
            target = report_ws.cell(row_number, column)
            if source.has_style:
                target._style = copy(source._style)
            if source.number_format:
                target.number_format = source.number_format
            if source.alignment:
                target.alignment = copy(source.alignment)
            if source.protection:
                target.protection = copy(source.protection)

    for trl in range(4, len(TRL_DEFINITIONS) + 1):
        row_number = 10 + trl
        section_id = row_number - 4
        report_ws.cell(row_number, 1, row_number - 4)
        report_ws.cell(row_number, 2, REPORT_SECTIONS[section_id - 1])
        report_ws.cell(row_number, 3, "Requirements, Evidence")
        requirement_range = f"Requirements!$A$5:$A${requirement_count + 4}"
        trl_range = f"Requirements!$B$5:$B${requirement_count + 4}"
        report_ws.cell(
            row_number, 4,
            f'=COUNTIFS({trl_range},{trl},{requirement_range},"?*")',
        )
        report_ws.cell(row_number, 6, "Y")

    for row_number in range(5, 31):
        report_ws.cell(row_number, 1, row_number - 4)
        report_ws.cell(row_number, 5, f'=IF(D{row_number}=0,"MISSING","Data present")')
    summary_row = 32
    report_ws.cell(summary_row, 4, '=COUNTIF(E5:E30,"MISSING")')
    for validation in report_ws.data_validations.dataValidation:
        validation.sqref = "F5:F30"


def json_backup(con):
    return {
        "format": "trl-management-backup",
        "version": 1,
        "project": {
            field: dict(con.execute("SELECT * FROM project WHERE id = 1").fetchone()).get(field, "")
            for field in PROJECT_FIELDS
        },
        "records": {
            name: [
                {field: row.get(field, "") for field in schema["fields"]}
                for row in records(con, name)
            ]
            for name, schema in SCHEMAS.items()
        },
        "report_sections": [
            dict(row) for row in con.execute(
                "SELECT id, title, included FROM report_sections ORDER BY id"
            )
        ],
    }


def restore_json(con, backup):
    if not isinstance(backup, dict) or backup.get("format") != "trl-management-backup":
        raise APIError(400, "This is not a TRL Management System backup.")
    imported = backup.get("records")
    if not isinstance(imported, dict) or set(imported) != set(SCHEMAS):
        raise APIError(400, "Backup is missing record collections.")
    sections = backup.get("report_sections", [])
    if not isinstance(sections, list):
        raise APIError(400, "Backup report sections must be a list.")
    replace_imported_data(con, backup.get("project", {}), imported, sections)
    audit(con, "backup", "all", "restored", "Local JSON backup restored")


class Handler(BaseHTTPRequestHandler):
    server_version = "TRLLocal/1.0"

    def log_message(self, fmt, *args):
        print(f"{self.address_string()} - {fmt % args}")

    def _check_local_request(self):
        host = self.headers.get("Host", "")
        if host not in {f"127.0.0.1:{PORT}", f"localhost:{PORT}"}:
            raise APIError(403, "Requests must use the local app address.")
        origin = self.headers.get("Origin")
        if origin and origin not in {f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}"}:
            raise APIError(403, "Cross-origin requests are not allowed.")

    def _body(self):
        try:
            size = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            raise APIError(400, "Invalid request length.")
        if size > MAX_BODY:
            raise APIError(413, "Request is too large.")
        return self.rfile.read(size)

    def _json_body(self):
        try:
            return json.loads(self._body().decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            raise APIError(400, "Request body must be valid JSON.")

    def _send_json(self, payload, status=200):
        encoded = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(encoded)

    def _send_bytes(self, content, content_type, filename=None):
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        if filename is not None:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(content)

    def _error(self, error):
        status = error.status if isinstance(error, APIError) else 500
        if status == 500:
            traceback.print_exc()
            message = "The local server could not complete the request."
        else:
            message = str(error)
        self._send_json({"error": message}, status)

    def do_GET(self):
        try:
            self._check_local_request()
            path = urlparse(self.path).path
            if path == "/":
                content = (ROOT / "index.html").read_bytes()
                self._send_bytes(content, "text/html; charset=utf-8")
                return
            if path == "/api/state":
                with connect() as con:
                    self._send_json(state(con))
                return
            chart_match = re.fullmatch(r"/api/charts/(\d+)\.png", path)
            if chart_match:
                chart_number = int(chart_match.group(1))
                if chart_number < 1 or chart_number > len(CHART_TITLES):
                    raise APIError(404, "Chart not found.")
                with connect() as con:
                    content = create_chart(state(con), chart_number)
                self._send_bytes(content, "image/png")
                return
            if path in {"/api/report.docx", "/api/report.pdf"}:
                with connect() as con:
                    snapshot = report_snapshot(con)
                if path.endswith(".docx"):
                    content = build_report_docx(snapshot)
                    content_type = (
                        "application/vnd.openxmlformats-officedocument."
                        "wordprocessingml.document"
                    )
                    filename = "TRL_Assessment_Report.docx"
                else:
                    content = build_report_pdf(snapshot)
                    content_type = "application/pdf"
                    filename = "TRL_Assessment_Report.pdf"
                self._send_bytes(content, content_type, filename)
                return
            if path == "/api/export.json":
                with connect() as con:
                    content = json.dumps(json_backup(con), ensure_ascii=False, indent=2).encode("utf-8")
                self._send_bytes(content, "application/json; charset=utf-8", "trl-backup.json")
                return
            if path == "/api/export.xlsx":
                self._send_bytes(
                    workbook_export(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "TRL_Management_System_export.xlsx",
                )
                return
            self._send_json({"error": "Not found."}, 404)
        except Exception as exc:
            self._error(exc)

    def do_POST(self):
        try:
            self._check_local_request()
            path = urlparse(self.path).path
            if path == "/api/import.xlsx":
                project, imported, report_sections = import_workbook(self._body())
                with connect() as con:
                    with con:
                        replace_from_workbook(con, project, imported, report_sections)
                self._send_json({"ok": True, "counts": {key: len(rows) for key, rows in imported.items()}})
                return
            if path == "/api/import.json":
                backup = self._json_body()
                with connect() as con:
                    with con:
                        restore_json(con, backup)
                self._send_json({"ok": True})
                return
            match = re.fullmatch(r"/api/requirements/([^/]+)/progress", path)
            if match:
                requirement_id = unquote(match.group(1))
                with connect() as con:
                    with con:
                        record = update_requirement_progress(
                            con, requirement_id, self._json_body()
                        )
                self._send_json(record)
                return
            if path == "/api/standard-requirements/restore":
                with connect() as con:
                    with con:
                        try:
                            restore_standard_requirements(con)
                        except (OSError, json.JSONDecodeError, TypeError, ValueError) as exc:
                            raise APIError(
                                409,
                                f"Cannot restore standard requirements from the master: {exc}",
                            )
                        integrity = verify_standard_requirements(con)
                        if not integrity["valid"]:
                            raise APIError(
                                500,
                                "Standard requirements remain inconsistent after restore: "
                                + " ".join(integrity["errors"]),
                            )
                self._send_json({"ok": True})
                return
            match = re.fullmatch(r"/api/records/([a-z_]+)", path)
            if match:
                collection = match.group(1)
                with connect() as con:
                    with con:
                        record = save_record(con, collection, None, self._json_body(), "POST")
                self._send_json(record, 201)
                return
            if path == "/api/project":
                with connect() as con:
                    with con:
                        record = project_update(con, self._json_body())
                self._send_json(record)
                return
            self._send_json({"error": "Not found."}, 404)
        except Exception as exc:
            self._error(exc)

    def do_PUT(self):
        try:
            self._check_local_request()
            path = urlparse(self.path).path
            match = re.fullmatch(r"/api/records/([a-z_]+)/([^/]+)", path)
            if match:
                collection, record_id = match.groups()
                with connect() as con:
                    with con:
                        record = save_record(
                            con, collection, unquote(record_id), self._json_body(), "PUT"
                        )
                self._send_json(record)
                return
            if path == "/api/report-sections":
                payload = self._json_body()
                if not isinstance(payload, list):
                    raise APIError(400, "Report sections must be a list.")
                with connect() as con:
                    with con:
                        for item in payload:
                            section = con.execute(
                                "SELECT title FROM report_sections WHERE id=?",
                                (int(item["id"]),),
                            ).fetchone()
                            if not section:
                                raise APIError(404, "Report section not found.")
                            included = 1 if section["title"].startswith("TRL ") else (
                                1 if item.get("included") else 0
                            )
                            con.execute(
                                "UPDATE report_sections SET included = ? WHERE id = ?",
                                (included, int(item["id"])),
                            )
                        audit(con, "report", "sections", "updated", "Report sections updated")
                self._send_json({"ok": True})
                return
            self._send_json({"error": "Not found."}, 404)
        except Exception as exc:
            self._error(exc)

    def do_DELETE(self):
        try:
            self._check_local_request()
            match = re.fullmatch(r"/api/records/([a-z_]+)/([^/]+)", urlparse(self.path).path)
            if not match:
                self._send_json({"error": "Not found."}, 404)
                return
            collection, record_id = match.groups()
            with connect() as con:
                with con:
                    delete_record(con, collection, unquote(record_id))
            self._send_json({"ok": True})
        except Exception as exc:
            self._error(exc)

    def do_OPTIONS(self):
        self.send_response(405)
        self.end_headers()


def main():
    initialize()
    with connect() as con:
        integrity = verify_standard_requirements(con)
    if not integrity["valid"]:
        print("WARNING: Standard requirements failed integrity validation.")
        for error in integrity["errors"]:
            print(f"  - {error}")
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"TRL Management System running at http://{HOST}:{PORT}")
    print(f"Local database: {DB_PATH}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping local server.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
