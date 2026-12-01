---
title: TRL Management System Changelog
description: Files changed for the TRL 1–9 migration, protections, dashboards, and reports
---

## 2026-12-01 TRL 1–9 Upgrade

### Application

* `server.py`: Migrated to the 132-criterion TRL 1–9 workbook; added standard integrity
  protections, completion tracking and audit logging, protected workbook export,
  live chart endpoints, DOCX/PDF report generation with eight charts, and automatic
  creation of ignored local config on a fresh clone.
* `index.html`: Added nine-level dashboard and requirement controls, locked standard
  requirement presentation, live dashboard charts, mandatory TRL report sections, and
  Word/PDF/HTML report actions.
* `requirements.txt`: Added Matplotlib, python-docx, and ReportLab for charts and reports.
* `tests/test_server.py`: Added coverage for migration preservation, locked standards,
  integrity restoration, completion logging, and eight-chart Word/PDF reports.
* `.gitignore`: Excluded the local password config, live SQLite database, backups, and
  generated Python bytecode from version control.
* `.gitattributes`: Kept Windows batch-file line endings and marked generated documents
  and workbooks as binary assets.
* `.github/workflows/pages.yml`: Added automatic GitHub Pages deployment for the
  static demo and its verified requirements master.
* `site/index.html`: Added a browser-only demo with all 132 standard criteria, local
  browser storage, cumulative gates, and explicit limits on unavailable backend features.

### Migration and data

* `data/migrate_1to9.py`: Added the repeatable workbook-to-SQLite migration and
  workbook-analysis generator.
* `data/trl_management.db`: Migrated the local database to the 132 standard criteria,
  preserving existing project and user-record data.
* `data/standard_requirements_master.json`: Added the ordered standard-criteria master
  and SHA-256 integrity value.
* `data/workbook_analysis.json`: Regenerated the workbook inventory for the TRL 1–9
  source.
* `config.json`: Generated the local master checksum and sheet-protection password;
  this file is ignored and recreated from the committed master on a fresh clone.

### Documentation and sample outputs

* `docs/TRL_MANAGEMENT_SYSTEM_ANALYSIS.md`: Updated the analysis with the 26-section
  report structure, standard locks, live charts, and GitHub Pages demo limitations.
* `samples/TRL_Assessment_SAMPLE.docx`: Added a clearly labelled sample Word report
  generated from synthetic test data.
* `samples/TRL_Assessment_SAMPLE.pdf`: Added a clearly labelled sample PDF report
  generated from synthetic test data.
* `CHANGELOG.md`: Recorded the files changed and the purpose of each change.

### Safety backup

* `backup/20261201_165413/`: Preserved the original `server.py`, `index.html`, and
  complete `data` directory before implementation. The source workbooks remain
  unchanged.
