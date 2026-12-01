---
title: TRL Management System Workbook Analysis
description: Analysis and proposed software requirements for a complete TRL 1 through TRL 9 management system
author: Copilot
ms.date: 2026-12-01
ms.topic: reference
keywords:
  - TRL
  - technology readiness
  - assessment
  - workbook analysis
estimated_reading_time: 15
---

## Executive summary

The source workbook is a structured, formula-driven TRL assessment system for recording project information, requirements, research, experiments, measurements, engineering work, laboratory tests, evidence, review status, reporting, and change history.

The current source is the TRL 1–9 workbook. It contains 13 worksheets, 132 preloaded standard requirements across all nine levels, 200 rows reserved for requirements, and formula-based assessment logic. The application imports these criteria into SQLite while preserving existing project and user-entered requirement data.

The application should preserve the workbook as the authority for:

* TRL 1 through TRL 9 framework criteria
* The existing critical and noncritical flags
* The satisfied requirement rule
* The evidence, experiment, laboratory test, and reading relationships
* The cumulative TRL gate
* The prohibition on assigning TRL from percentage completion alone
* The expanded 26-section report structure, including one section for each TRL

The workbook does not contain populated project results. It is currently a template that enforces data structure and assessment behavior.

## Analysis scope and source integrity

| Item | Result |
|------|--------|
| Source file | `C:\TRL_APP\data\TRL_Management_System 1to9.xlsx` |
| File size | 156669 bytes |
| SHA-256 | `2b64aca7b53c004409dfebb55ce5f688bba710d10580c8f64762dc16982f4b63` |
| Worksheet count | 13 |
| VBA macros | None detected |
| External workbook links | None detected |
| Protected worksheets | 13 |
| Preloaded requirements | 132 |
| Reserved requirement rows | 200 |
| Formula cells | 4661 across the data and dashboard sheets |

The workbook was read in formula mode and was not modified during this analysis.

## Existing workbook functionality

### Project setup

The Project sheet contains 14 project fields:

* Project title
* Technology or product name
* Project ID
* Organization or institution
* Principal investigator
* Research team members
* Project start date
* Current formally declared TRL
* Target TRL
* Technology domain
* Project description
* Problem statement
* Proposed solution
* Technology objectives

Current TRL and Target TRL use dropdown validation sourced from the TRL values in Lists.

### TRL framework and requirements

The Requirements sheet is the primary assessment register. It contains 21 columns and reserves 200 rows.

The preloaded framework includes:

* 9 requirements at TRL 1
* 18 requirements at TRL 2
* 21 requirements at TRL 3
* 22 requirements at TRL 4
* 13 requirements at TRL 5
* 17 requirements at TRL 6
* 12 requirements at TRL 7
* 9 requirements at TRL 8
* 11 requirements at TRL 9
* 50 critical requirements and 82 noncritical requirements

The requirement fields are:

* Requirement ID
* TRL
* TRL definition
* Category, T for technology, M for management, or P for program
* Assessment criterion
* Critical flag
* Evidence required
* Technology-specific requirement
* Expected outcome
* Verification method
* Acceptance criteria
* Activity status
* Reviewer decision
* Reviewer comments
* Evidence records
* Verified evidence
* Experiments linked
* Laboratory tests linked
* Failed tests or experiments
* Assessment state
* Evidence gap flag

All 132 standard criteria are preloaded. In the application their framework fields are immutable; users update progress, reviewer decisions, technical inputs, comments, and linked evidence without changing the source criterion.

### Research register

The Research sheet records one row per research item with:

* Entry ID
* TRL
* Category
* Title or topic
* Detail or content
* Source or citation
* Requirement ID
* Activity status

Entry IDs are generated in the format `RS-001`, `RS-002`, and so on based on row position.

### Experiment and reading workflow

The Experiments sheet records one row per experiment:

* Experiment ID
* Associated TRL
* Requirement ID
* Experiment title
* Experiment date
* Test objective
* Equipment and instruments
* Calibration details
* Activity status
* Observations
* Deviations
* Results summary
* Remarks
* Readings recorded
* Failed readings
* Pass or fail status

Experiment IDs are generated from row position in the format `EXP-001`.

The Readings sheet records one row per measurement:

* Experiment ID
* TRL
* Parameter measured
* Expected value
* Actual reading
* Units
* Tolerance
* Manual qualitative result
* Deviation
* Pass or fail
* Observations
* Remarks

The existing reading rule calculates deviation as actual minus expected and marks quantitative readings as PASS or FAIL when the absolute deviation is within tolerance. A manual qualitative result takes precedence. Missing required measurement values produce INCOMPLETE or CHECK VALUES.

An experiment has no readings, a pass, or a fail based on aggregated readings:

* No readings produces NO READINGS
* One or more failed readings produces FAIL
* Otherwise, the experiment produces PASS

### Engineering register

The Engineering sheet records technical problems and engineering solutions with:

* Record ID
* TRL
* Requirement ID
* Identified technical problem
* Proposed engineering solution
* Design methodology
* Technical specifications
* Calculations
* Algorithms and implementation details
* Hardware or software components
* Design iterations
* Challenges
* Corrective actions
* Performance improvements
* Validation results
* Issue status
* Activity status

Record IDs are generated in the format `ENG-001`.

### Laboratory test register

The LabTests sheet records one laboratory test per row:

* Test ID
* TRL stage
* Requirement ID
* Test methodology
* Laboratory environment
* Test setup
* Equipment used
* Test parameters
* Expected performance
* Observed performance
* Test results
* Validation status
* Supporting evidence ID
* Test report reference
* Reviewer
* Reviewer comments
* Review date

Test IDs are generated in the format `LT-001`.

### Evidence repository

The Evidence sheet has 13 fields, including:

* Evidence ID
* Requirement ID
* Associated TRL
* Evidence title
* Evidence category
* Description
* File name
* File location or hyperlink
* Upload date
* Version
* Verification status
* Reviewer comments
* Linked experiment or test ID

Evidence IDs are generated in the format `EV-001`. Associated TRL is derived from the linked Requirement ID.

Only evidence with Verification status equal to Verified counts toward requirement satisfaction.

### Assessment dashboard

The Dashboard derives:

* Project title
* Declared current TRL
* Target TRL
* Evidence-supported indicative level
* Declared-versus-evidence progression status
* Applicable requirements per level
* Satisfied requirements
* Pending requirements
* Completion percentage
* Applicable critical requirements
* Critical satisfied requirements
* Critical open requirements
* Evidence coverage percentage
* Gate status
* Cumulative gate
* Overall evidence totals
* Failures and open issues

The Dashboard is explicitly informational. It does not award a TRL.

### Report structure

The source workbook's Report sheet defines 20 sections and lists only TRL 1 through TRL 3:

1. Executive Summary
2. Project Background
3. Technology Description
4. Problem Statement
5. Research and Scientific Foundation
6. TRL Assessment Methodology
7. TRL 1
8. TRL 2
9. TRL 3
10. Research and Development Activities
11. Engineering Solutions
12. Experimental Methodology
13. Laboratory Results
14. Technical Analysis
15. Validation and Verification
16. Evidence Register
17. Limitations and Technical Challenges
18. Conclusion
19. Recommendations and Future Work
20. References and Appendices

The application extends this structure to 26 sections by adding TRL 4 through TRL 9.
All nine TRL sections are mandatory in generated reports; other sections can be
selected for inclusion. Reports are generated from live SQLite data in Word and PDF
formats, with an additional printable HTML option.

## Current application implementation

The application loads the 132 standard requirements from the TRL 1–9 workbook. It
locks their fixed framework fields through API checks and SQLite triggers, and
verifies their ordered IDs and fixed values against a SHA-256-protected master file.
Each local installation creates its own sheet-protection password configuration;
the local configuration and SQLite database are excluded from version control.
If integrity validation fails, the UI presents the errors and a restore action;
Word and PDF report generation is blocked until the standards are restored.

Users can mark a requirement completed, but that tick does not satisfy it. Satisfaction
still requires a Met reviewer decision and at least one linked Verified evidence
record. Tick changes are recorded in the audit log.

The dashboard displays live charts for requirements by TRL, completion percentage,
critical criteria and cumulative gate status, and declared/evidence-supported/target
TRL progression. Word and PDF reports include all eight 200-DPI charts, with the
remaining four charts placed in the related evidence, analysis, test, and engineering
sections. Empty data sets render a "No data yet" chart instead of failing report
generation.

The report dependencies are `matplotlib`, `python-docx`, and `reportlab`. Launch the
local application with `run.bat` or `python server.py`.

### GitHub Pages static demo

The `site` directory is deployed to the GitHub Pages project site by
`.github/workflows/pages.yml`. The static demo loads the same 132-criterion master and
checks its SHA-256 checksum in the browser. Project details and demo progress are
stored in the visitor's browser only.

GitHub Pages does not run the Python API or SQLite database. The static demo does not
upload evidence, provide shared or cross-device records, or generate Word/PDF reports.
No local project database or password configuration is included in the Pages artifact.

## Existing formulas and relationships

### Requirement satisfaction

A requirement is SATISFIED only when all of the following are true:

* The requirement has an ID
* The reviewer decision is Met
* At least one evidence record linked to the requirement has Verification status Verified

The existing Assessment state logic is:

* N/A produces NOT APPLICABLE
* Not Met produces NOT MET
* Met with at least one verified evidence record produces SATISFIED
* Met without verified evidence produces MET - NEEDS VERIFIED EVIDENCE
* Otherwise, the state is OPEN

The Evidence gap flag is:

* NO EVIDENCE when no evidence is linked
* EVIDENCE UNVERIFIED when evidence exists but none is verified
* FAILED TEST LINKED when failed experiments or laboratory tests are linked
* OK when verified evidence exists and no linked failures are found

### TRL gate

A TRL level is ready for formal review when there is at least one applicable critical criterion and no critical criteria are open. A level with no critical criteria is not ready under the existing logic.

The cumulative gate is chained. Level 2 remains closed unless level 1 and level 2 gates are both open. This pattern continues through level 9.

The Dashboard's evidence-supported level is the number of cumulative gates that have opened. It is indicative. Formal declaration remains a manual reviewer decision on Project.

### Reference relationships

The workbook uses IDs and formulas rather than database constraints:

* Requirements link evidence through Requirement ID
* Requirements link experiments and laboratory tests through Requirement ID
* Evidence derives TRL from Requirement ID
* Readings link to experiments through Experiment ID
* Readings derive TRL from Experiment ID
* Laboratory tests support Requirement ID and evidence ID
* Engineering records link to requirement IDs

This model is suitable for migration to a relational database with foreign keys and uniqueness constraints.

## Existing data validation

The workbook has dropdown validation for:

* TRL values
* Requirement categories
* Critical flags
* Activity statuses
* Reviewer decisions
* Verification methods
* Evidence categories
* Evidence statuses
* Issue statuses
* Laboratory validation statuses
* Research categories
* Manual qualitative results
* Review statuses

The Lists sheet is the validation source for these values.

The workbook uses cell protection and conditional formatting. It does not use named ranges.

## TRL 1 through TRL 9 readiness model

| TRL | Stage definition | Requirements | Critical | Application behavior |
|-----|------------------|--------------|----------|----------------------|
| 1 | Basic principles observed and reported | 9 | 3 | Immutable framework criteria; cumulative evidence gate |
| 2 | Technology concept formulated | 18 | 6 | Immutable framework criteria; cumulative evidence gate |
| 3 | Experimental proof of concept | 21 | 9 | Immutable framework criteria; cumulative evidence gate |
| 4 | Component and/or system validation in lab | 22 | 9 | Immutable framework criteria; cumulative evidence gate |
| 5 | Laboratory scale, similar system validation in relevant environment | 13 | 4 | Immutable framework criteria; cumulative evidence gate |
| 6 | Engineering/pilot-scale prototype demonstrated in relevant environment | 17 | 11 | Immutable framework criteria; cumulative evidence gate |
| 7 | Full scale system prototype demonstration in operational environment | 12 | 6 | Immutable framework criteria; cumulative evidence gate |
| 8 | System complete and qualified through test and demonstration | 9 | 5 | Immutable framework criteria; cumulative evidence gate |
| 9 | Actual system proven in operational environment over full range of expected conditions | 11 | 6 | Immutable framework criteria; cumulative evidence gate |

The requirement range is loaded by scanning to the last populated Requirement ID. Standard IDs retain their existing identifiers; new standards are added without deleting project, evidence, experiment, reading, or technical-record data.

## Proposed software enhancements

These items are proposed changes. They do not replace workbook behavior unless explicitly accepted during implementation.

### Identity and access

* Role-based access for administrators, assessors, reviewers, researchers, and auditors
* Project membership and scope restrictions
* Read-only review mode
* Audit history for every status, score, and reviewer decision
* Electronic signatures or verified review attestations

### Project management

* Central project registry
* Project versions and revisions
* Target and current TRL history
* Formal TRL declaration workflow
* Configurable project types and technology domains
* Dashboard subscriptions and reminder notifications

### Assessment management

* Dynamic criterion sets for TRL 1 through TRL 9
* Requirement editing with change approval
* Reuse of approved requirements across projects
* Project-specific requirement copies
* Criticality and N/A approval
* Requirement comments and review threads
* Bulk validation and data quality checks
* Historical assessment snapshots

### Evidence and document management

* Secure evidence upload and virus scanning
* Versioned evidence records
* Metadata, checksums, and immutable audit entries
* Preview and direct download
* Configurable document retention
* Evidence review queue
* Explicit reviewer and review date
* Rejection reason and resubmission workflow

### Experiment and readings workflow

* Calibration instrument registry
* Equipment validation status
* Structured experiment templates
* Unit-aware readings
* Configurable tolerance rules
* Qualitative result enum
* Reading import and CSV export
* Anomalous reading and failure notifications

### Laboratory and engineering workflow

* Linked engineering, experiment, laboratory, and evidence records
* Issue tracking with owners and due dates
* Corrective and preventive action records
* Validation review and approval
* Change control for design iterations

### Reporting

* Configurable report section inclusion
* Word and PDF export
* Repeatable document templates
* Report generation traceability
* Evidence appendix generation
* Dashboard and assessment exports
* Workbook-compatible import and export

### Integration and migration

* Workbook import that preserves IDs and relationships
* Workbook export that retains formulas and layout
* Import validation and dry-run preview
* Conflict detection for existing project IDs
* API for integration with document repositories or laboratory systems

## Proposed domain model

The application should use first-class entities for projects and linked evidence:

* Project
* ProjectMember
* TrlLevel
* Criterion
* Requirement
* RequirementReview
* ResearchRecord
* Experiment
* Reading
* EngineeringRecord
* LaboratoryTest
* Evidence
* EvidenceReview
* ReportTemplate
* Report
* ChangeLogEntry
* User
* Role

Key relationships:

* One project has many requirements
* One requirement belongs to one TRL level
* One requirement has many evidence records
* One requirement has many research, experiment, engineering, and laboratory records
* One experiment has many readings
* One evidence record may be linked to an experiment or laboratory test
* One project has many formal TRL declarations
* One change log entry may refer to a project, requirement, evidence, or review

The data model must not infer status only from calculated percentages. It must store both calculated presentation values and independent review decisions.

## Preserved business rules

The first implementation must preserve these rules exactly:

* Project.CurrentTRL is a formal reviewer declaration, never an automated formula result
* A requirement is satisfied by reviewer Met status plus at least one verified evidence record
* N/A is not applicable and must be handled separately
* A critical open requirement blocks the applicable TRL gate
* A level with no requirements is not ready
* A level with no critical criteria is not ready
* Lower TRL gates remain cumulative prerequisites for higher gates
* Evidence coverage percentage is informative and never a gate
* Experiment pass or fail is derived from readings unless there are no readings
* Reading absolute deviation is compared with tolerance for quantitative values
* Manual qualitative result takes precedence
* A failed linked reading or laboratory test contributes to the evidence gap flag
* IDs are unique and human-readable

## Workbook import and migration requirements

The importer should produce a validation report before any data is committed.

Required validation checks:

* Duplicate project IDs
* Duplicate requirement IDs
* Unknown TRL values
* Invalid category values
* Unknown Requirement ID references
* Unknown Experiment ID references
* Unknown Laboratory Test ID references
* Invalid reviewer decisions
* Invalid evidence verification statuses
* Missing evidence file locations
* Invalid date values
* Invalid reading numeric values
* Formula cells that contain unexpected values
* Unsupported workbook sheet names or column changes

The importer must preserve:

* Existing Requirement IDs
* Existing Experiment IDs
* Existing Test IDs
* Existing Evidence IDs
* Existing reviewer decisions
* Existing activity statuses
* Existing file links
* Existing row-level values

The importer should not silently recalculate or overwrite the reviewed TRL level.

## Export and compatibility requirements

The application should support two export modes:

* Native workbook export matching the existing sheet structure
* Readable tabular exports for reporting and interoperability

Workbook export must preserve:

* The 13-sheet structure
* Existing formula cells and relationships
* Dropdown validation lists
* Sheet protection conventions
* Dashboard semantics
* 26-section report structure, including separate TRL 1–9 sections
* Existing IDs and values

The application should first export a copy for validation, not overwrite the original workbook.

## User workflow

The proposed primary workflow is:

1. Create or import a project
2. Establish project metadata and target TRL
3. Load the standard 132 criteria for TRLs 1 through 9
4. Add permitted technical inputs and custom requirements
5. Record research, experiments, readings, engineering work, and laboratory tests
6. Upload and link evidence
7. Submit requirements for reviewer assessment
8. Reviewer marks N/A, Met, or Not Met
9. Reviewer verifies evidence separately
10. Assess each TRL gate from the cumulative critical criteria
11. Review Dashboard gaps and failures
12. Declare the current TRL through formal approval
13. Generate, review, and export the report
14. Preserve every change in the audit log

## Proposed implementation phases

### Phase 1: Domain and migration foundation

* Create project, requirement, evidence, research, experiment, reading, engineering, laboratory, and change-log entities
* Preserve existing IDs and formulas as migration rules
* Implement workbook import validation
* Implement read-only workbook preview
* Implement role-based project access

### Phase 2: Assessment workflow

* Add requirement editing and approval
* Add evidence submission and verification
* Implement the requirement satisfaction rule
* Implement cumulative TRL gates
* Implement Dashboard calculations

### Phase 3: Evidence and technical registers

* Add evidence versioning and secure storage
* Add experiment and reading entry
* Add engineering and laboratory registers
* Implement linked failures and gap indicators

### Phase 4: Reporting and review

* Generate the 26-section report from live application data
* Export Word and PDF reports with live-data charts
* Add formal TRL declaration
* Add report review and approval
* Add workbook-compatible export

### Phase 5: Operational hardening

* Add notifications and due dates
* Add audit analytics
* Add backup and retention controls
* Add API and system integration
* Perform framework and calculation parity testing

## Acceptance criteria for implementation

The implementation is not complete unless:

* All 132 standard criteria are present with the expected per-TRL and critical counts
* Standard requirement IDs and fixed fields are integrity-checked and protected
* All existing dropdown values remain available
* The reviewer Met decision and verified evidence rule are enforced
* A TRL never changes automatically from percentage
* Lower TRL gates constrain higher cumulative gates
* Reading deviation and pass or fail calculations match the workbook
* Experiment pass or fail calculations match the workbook
* Evidence-associated TRL derives from the valid Requirement ID
* Invalid Requirement, Experiment, Test, and Evidence references are rejected or clearly reported
* Workbook import has no silent data loss
* Exported data matches an approved test workbook
* Formal TRL declaration requires reviewer approval
* Every status and review change creates an audit entry

## Data quality and known workbook limitations

* Application imports scan dynamically to the last populated Requirement ID; the source workbook retains reserved formula rows
* Tables do not enforce cross-sheet referential integrity
* File evidence is represented only by a filename or location string
* No persistent approval signature or formal review transaction exists
* Change history is a free-entry register
* Workbook formulas are not a reliable audit trail for historical revisions
* The source workbook's Report sheet lists TRL 1–3; application exports extend it with TRL 4–9
* Completion percentage can imply readiness unless UI copy and logic reinforce the critical gate

## Resolved decisions

* The existing workbook remains the behavioral reference during implementation
* Existing framework criteria and formulas are preserved, not redesigned
* The TRL 1–9 source workbook is authoritative for the 132 standard criteria
* Formal TRL declaration remains human reviewer controlled
* The application can enhance workflow, but cannot award a TRL from percentages
* Import and export must be tested as reversible migrations

## Documentation and implementation boundary

The source workbooks remain unchanged. The application uses the TRL 1–9 workbook as
its source template, and the migration preserves existing user-entered records while
adding the expanded standard criterion set. Sample Word and PDF reports use only
synthetic test data and are clearly labelled SAMPLE.
