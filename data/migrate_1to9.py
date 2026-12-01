from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
SOURCE_WORKBOOK = DATA_DIR / "TRL_Management_System 1to9.xlsx"
ANALYSIS_PATH = DATA_DIR / "workbook_analysis.json"
sys.path.insert(0, str(ROOT))

import server


def workbook_analysis(workbook_path: Path) -> dict:
    workbook = load_workbook(workbook_path, data_only=False, read_only=False)
    sheets = []
    try:
        for worksheet in workbook.worksheets:
            populated_cells = []
            formulas = []
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    populated_cells.append({
                        "coord": cell.coordinate,
                        "value": cell.value,
                        "data_type": cell.data_type,
                    })
                    if cell.data_type == "f":
                        formulas.append({
                            "coord": cell.coordinate,
                            "formula": cell.value,
                        })
            tables = [
                {"name": table.name, "ref": table.ref}
                for table in worksheet.tables.values()
            ]
            validations = [
                {
                    "range": str(validation.sqref),
                    "type": validation.type,
                    "formula1": validation.formula1,
                    "formula2": validation.formula2,
                }
                for validation in worksheet.data_validations.dataValidation
            ]
            sheets.append({
                "name": worksheet.title,
                "dimensions": worksheet.calculate_dimension(),
                "max_row": worksheet.max_row,
                "max_column": worksheet.max_column,
                "merged": [str(item) for item in worksheet.merged_cells.ranges],
                "tables": tables,
                "data_validations": validations,
                "freeze_panes": str(worksheet.freeze_panes),
                "auto_filter": worksheet.auto_filter.ref,
                "formulas": formulas,
                "populated_cells": populated_cells,
                "conditional_formats": len(worksheet.conditional_formatting),
                "charts": len(worksheet._charts),
            })
        properties = workbook.properties
        defined_names = list(workbook.defined_names.keys())
        metadata = {
            "creator": properties.creator,
            "title": properties.title,
            "subject": properties.subject,
            "description": properties.description,
        }
    finally:
        workbook.close()

    return {
        "file": str(workbook_path.relative_to(ROOT)),
        "size_bytes": workbook_path.stat().st_size,
        "sheetnames": [sheet["name"] for sheet in sheets],
        "defined_names": defined_names,
        "properties": metadata,
        "sheets": sheets,
    }


def main() -> None:
    if not SOURCE_WORKBOOK.is_file():
        raise FileNotFoundError(f"New source workbook not found: {SOURCE_WORKBOOK}")
    server.ensure_standard_master_assets()
    result = server.migrate_to_1to9()
    analysis = workbook_analysis(SOURCE_WORKBOOK)
    ANALYSIS_PATH.write_text(
        json.dumps(analysis, ensure_ascii=False, indent=2, default=str) + "\n",
        encoding="utf-8",
    )
    print(
        f"Migrated {result['requirements']} requirements and "
        f"{result['report_sections']} report sections."
    )
    print(f"Workbook analysis written to {ANALYSIS_PATH}")


if __name__ == "__main__":
    main()
