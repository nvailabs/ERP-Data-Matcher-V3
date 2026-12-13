# ERP Matcher — Excel Data Migration Assistant

**Local Excel matching and value migration for ERP implementation teams**

ERP Matcher helps transfer identifiers and other values between Excel workbooks when migrating from a legacy ERP system (such as ePromise) to ERPNext. It combines exact matching and a user-provided name mapping workbook with validation, an audit report and verified Excel export. It is intended for procurement, accounts, sales, master-data and migration teams.

> **Internal use:** Process company workbooks locally. Do not commit real company data, generated reports, credentials or migration records to Git. Use a private, organization-approved repository.

## Contents

- [1. Features](#1-features)
- [2. Installation and startup](#2-installation-and-startup)
- [3. Prepare the three workbooks](#3-prepare-the-three-workbooks)
- [4. User manual](#4-user-manual)
- [5. Matching rules and examples](#5-matching-rules-and-examples)
- [6. Validation and audit reports](#6-validation-and-audit-reports)
- [7. Sample datasets and acceptance testing](#7-sample-datasets-and-acceptance-testing)
- [8. Privacy and security](#8-privacy-and-security)
- [9. Troubleshooting](#9-troubleshooting)
- [10. Project architecture](#10-project-architecture)
- [11. Developer verification](#11-developer-verification)
- [12. Git repository and team collaboration](#12-git-repository-and-team-collaboration)
- [13. Limitations and release checklist](#13-limitations-and-release-checklist)

## 1. Features

- Dynamic selection of source, destination and mapping columns; no supplier-specific code changes are required.
- Excel `.xlsx` and `.xlsm` input support, worksheet and header-row selection.
- Exact matching first, then mapping-based fallback; no automatic fuzzy matching or guessing of conflicting identifiers.
- Repeated destination names can receive the same source value across multiple transaction rows.
- Existing destination values are preserved by default; optional overwrite requires deliberate selection.
- Protection for formula cells, Excel error cells and text identifiers containing leading zeros.
- Two-screen workflow: Upload & Configure, then Export & Download.
- Separate updated destination workbook and detailed matching audit workbook.
- Blocking validation errors prevent export; the Generate button serves as warning acknowledgement.
- Session-based workbooks, results, statistics and downloads; no required database or permanent migration history.

## 2. Installation and startup

### 2.1 Prerequisites

| Requirement | Guidance |
|---|---|
| Operating system | Windows 10/11; instructions use PowerShell |
| Python | Development environment used Python 3.14.2; use the version approved by the project maintainer and compatible with the committed dependencies |
| Git | Required to clone and update the repository |
| Browser | Edge, Chrome or another supported modern browser |
| Excel | Recommended for preparing and checking workbooks; not required by the Python matching engine |
| RAM | Depends on workbook size; allow sufficient memory for all three inputs, parsed data, validation and generated outputs |

Install Python from <https://www.python.org/downloads/> and Git from <https://git-scm.com/downloads> if they are not already available. Check that both commands work:

```powershell
python --version
git --version
```

### 2.2 Clone the project

Obtain the actual private repository URL and access permission from the maintainer. Replace the placeholder before running the following commands:

```powershell
cd E:\projects
git clone <PRIVATE_REPOSITORY_URL> matcher
cd matcher
```

The parent folder may be changed to any approved local development location. Always run application commands from the repository root (the folder containing `app.py`).

### 2.3 Create and activate a virtual environment

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m pip check
```

The prompt should display `(.venv)` after activation. A clean environment prevents dependencies from conflicting with other projects. The expected main dependencies are Streamlit, pandas and openpyxl; pytest is used for tests. The committed `requirements.txt` is the authoritative dependency list.

If activation is blocked by PowerShell policy, do not weaken organization security settings. Use the environment's Python executable directly instead:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py
```

### 2.4 Start the application

```powershell
python -m streamlit run app.py
```

Open <http://127.0.0.1:8501> if the browser does not open automatically. Keep the terminal running while using the application. Press `Ctrl+C` in the terminal to stop the server after use.

### 2.5 Start on subsequent days

```powershell
cd E:\projects\matcher
.\.venv\Scripts\Activate.ps1
python -m streamlit run app.py
```

Each team member should run a local instance. This project is not configured as a shared LAN or internet-facing service.

## 3. Prepare the three workbooks

| Role | Purpose | Example |
|---|---|---|
| Source | Authoritative values to retrieve | Legacy supplier master with account codes |
| Destination | Existing transaction or master-data rows to update | ERPNext GRN import workbook |
| Mapping | Old-to-new name relationships | Supplier names used by both ERP systems |

The application retrieves values from the source workbook, not from the mapping workbook. The mapping workbook only resolves differences in comparison names.

### 3.1 Source workbook

Example worksheet: `Legacy Suppliers`.

| Supplier Name | Account Code | Category |
|---|---|---|
| Atlas Steel Trading LLC | 000125401 | Steel |
| Horizon Electrical Supplies LLC | 000125402 | Electrical |
| Oasis Ready Mix LLC | 000125403 | Concrete |

Account codes shown here are fictional. Store codes that require leading zeros as Excel **Text**. Formatting a cell as Text after zeros have already been lost does not restore them.

### 3.2 Destination workbook

Example worksheet: `Purchase Receipts`.

| GRN Number | Supplier | Supplier Account Code | Quantity |
|---|---|---|---:|
| GRN-2026-00001 | Atlas Steel Trading LLC | | 20 |
| GRN-2026-00002 | Horizon Electrical | | 15 |
| GRN-2026-00003 | Atlas Steel Trading LLC | | 40 |
| GRN-2026-00004 | Unknown Vendor LLC | | 10 |

The target column must already exist. Other columns, transaction rows and workbook contents should be retained subject to exporter support and verification. The tool does not create an ERPNext import template from scratch.

### 3.3 Mapping workbook

Example worksheet: `Name Mapping`.

| Old Supplier Name | New Supplier Name | Remarks |
|---|---|---|
| Horizon Electrical | Horizon Electrical Supplies LLC | Legacy name |
| Oasis Concrete | Oasis Ready Mix LLC | Name variation |

For this example, the old-name column contains destination-side aliases and the new-name column contains source-side canonical names. Choose the mapping columns according to that direction, even if your actual column labels differ.

### 3.4 Input preparation checklist

- Save inputs as `.xlsx` or `.xlsm` (not `.xls` or `.csv`).
- Use a single header row with unique, nonempty column names and existing data rows.
- Select the correct worksheet and physical Excel header row for each file; row 1 is the default.
- Remove unnecessary merged headings, stray formatting or excessive used ranges from working copies where appropriate.
- Keep account identifiers in the same intended data type; numeric and text comparison keys are not automatically treated as interchangeable.
- Confirm that source identifiers are authoritative and mappings are approved by the responsible business team.
- Do not put placeholder account codes into blank target cells unless they should be preserved.
- Keep original workbooks unchanged as a reference.

## 4. User manual

### 4.1 Main navigation

| Section | Purpose |
|---|---|
| Dashboard | Current-session migration statistics and shortcuts |
| Excel Data Matching | Upload, configure, process and export workbooks |
| Data Validation | Current migration validation findings |
| Migration History | Temporary session job summaries, not a permanent audit database |
| Settings | Configuration, privacy diagnostics and local storage information |
| Help & Guide | Application guidance |

### 4.2 Screen 1 — Upload & Configure

1. Open **Excel Data Matching** from the sidebar.
2. Upload the source, destination and mapping workbooks into their respective cards.
3. Wait until each workbook is marked Ready. Expand **Worksheet & header** when the required data is not on the first worksheet or header row 1.
4. Check that the displayed worksheet, record count and column count are correct. Use the optional workbook previews if needed.
5. Select all six matching columns immediately below the upload cards:

| Selection | Example value | Meaning |
|---|---|---|
| Source comparison | Supplier Name | Source lookup key |
| Source retrieval | Account Code | Source value to copy |
| Destination comparison | Supplier | Destination lookup key |
| Destination target | Supplier Account Code | Destination field to update |
| Mapping old value | Old Supplier Name | Destination-side alias |
| Mapping new value | New Supplier Name | Source-side canonical name |

6. Leave **Overwrite existing destination values** unchecked unless the business owner explicitly authorizes replacement.
7. Click **Confirm & Process Migration** once. The application confirms inputs, validates the selected configuration, executes matching, validates results and generates the report. If successful, it opens the second screen automatically. There is no separate Start Migration button.

If pre-validation fails, correct the workbook or column selections and retry. Processing runs synchronously; do not refresh the browser or stop the server while a large workbook is being processed.

### 4.3 Screen 2 — Export & Download

1. Review the migration totals and expand validation warnings or detailed matching results when necessary.
2. Accept or edit the two suggested filenames. For `GRN.xlsx`, typical defaults are `GRN_updated.xlsx` and `matching_report_GRN.xlsx`.
3. Click **Generate Verified Excel Files**. This click acknowledges the applicable warnings; there is no separate acknowledgement checkbox. Unresolved records will remain unchanged. Blocking errors cannot be acknowledged away.
4. After successful generation, download **Updated Excel** and **Matching Report**.
5. Save the files to an approved local location. Open and review both before any ERPNext import.

For macro-enabled destination files, retain the required `.xlsm` output extension. The audit report uses `.xlsx`. Choose distinct filenames that do not match the uploaded originals. Use plain filenames, not filesystem paths.

### 4.4 Edit, repeat or finish

- **Edit workbooks & configuration:** returns to the first screen. Merely viewing unchanged inputs should retain the current migration; changing inputs or matching selections invalidates dependent results.
- **Replace / Remove:** explicitly replaces or removes a retained workbook. Cancel replacement to keep the current workbook.
- **Start new migration / Reset all uploads:** clears the current workflow but retains temporary session statistics and history.
- **Clear All Session Data:** use the privacy control in the sidebar and confirm to clear all application working state, generated export references and temporary migration history.
- Stop the server when finished. Downloaded files and original files are not deleted by session cleanup.

## 5. Matching rules and examples

### 5.1 Decision flow

```mermaid
flowchart TD
    A[Destination record] --> B{Protected cell or existing value to preserve?}
    B -->|Yes| C[Retain original value]
    B -->|No| D{Valid exact source match?}
    D -->|Unique usable value| E[Copy source value]
    D -->|Conflicting or unusable source match| F[Review required; retain original]
    D -->|No direct match| G{Valid mapping to source?}
    G -->|Unique usable value| E
    G -->|Missing or conflicting| F
    E --> H[Validate and verify export]
    C --> H
    F --> H
```

Normalization can handle case, surrounding whitespace, internal whitespace and Unicode differences. It is not semantic or fuzzy matching. Similar-looking but different supplier names require a valid mapping. A direct source match takes precedence over mapping fallback.

### 5.2 Worked example

Using the three example workbooks above, the expected destination result is:

| GRN Number | Supplier | Supplier Account Code | Outcome |
|---|---|---|---|
| GRN-2026-00001 | Atlas Steel Trading LLC | 000125401 | Exact |
| GRN-2026-00002 | Horizon Electrical | 000125402 | Mapping |
| GRN-2026-00003 | Atlas Steel Trading LLC | 000125401 | Exact, repeated supplier |
| GRN-2026-00004 | Unknown Vendor LLC | *(blank)* | Unmatched |

### 5.3 Duplicate handling

| Situation | Behaviour |
|---|---|
| Same supplier appears in multiple destination GRNs | Populate each eligible row with the same resolved code |
| Duplicate source names with identical valid codes | Can resolve consistently; may be reported as a duplicate finding |
| Duplicate source names with conflicting codes | Ambiguous; no guessed value |
| Duplicate mapping relationships pointing to the same valid target | May resolve consistently |
| Conflicting mapping targets | Review required when mapping fallback is needed |
| Existing target value and overwrite disabled | Preserve existing value |
| Formula or Excel error in a protected target cell | Retain protected cell |

Repeated transaction suppliers are normal. The current validator may still display duplicate warnings even when matching is successful. Do not interpret every duplicate warning as a failed transaction. Strict uniqueness validation, where configured, can block a migration; the simplified page uses default validation options.

### 5.4 Other supported use cases

The same workflow can transfer customer IDs, item codes, employee identifiers, account codes or project references, provided the selected source, destination and mapping columns represent the correct relationships. It does not directly connect to or write to an ERP database.

## 6. Validation and audit reports

Validation runs before migration, after migration and during import-readiness/export checks. The exporter performs its own verification before making downloads available.

| Severity | Meaning | Required action |
|---|---|---|
| Error | Blocking issue | Correct inputs/configuration before export |
| Warning | Nonblocking issue requiring awareness | Review affected records; generating files acknowledges warnings |
| Information | Contextual finding | Review as needed |

A successful export is not a guarantee that every account code was populated or that ERPNext will accept the workbook. Unmatched, ambiguous, missing-source and protected records retain their original target value; if that value was blank, it remains blank.

The separate matching report contains the following worksheets (as defined by the report module):

| Worksheet | Contents |
|---|---|
| Summary | Migration totals and outcome statistics |
| Matching Report | Detailed row-level matching decisions |
| Exact Matches | Direct source matches |
| Mapping Matches | Matches resolved via mapping |
| Unmatched Records | Rows without a usable match |
| Ambiguous Records | Conflicting or ambiguous matches |
| Review Required | Records needing attention |
| Validation Issues | Pre/post/import-readiness findings |
| Mapping Issues | Mapping inconsistencies |

Use the report's destination Excel row reference to locate the affected record. Correct the authoritative source or mapping workbook and rerun the migration. Never fill codes by guessing.

**Before importing into ERPNext:** reconcile record counts, inspect unmatched/ambiguous rows, verify a sample of exact and mapped account codes, check leading zeros, compare original and updated worksheets, confirm import template fields and required links, and test in a non-production ERPNext environment. Obtain business-owner approval before production import.

## 7. Sample datasets and acceptance testing

Place only approved synthetic sample workbooks in `sample_data/` if the maintainer chooses to distribute them. The files listed below were prepared for testing; they are not necessarily already committed to the repository.

| Dataset | Source | Destination | Mapping |
|---|---|---|---|
| Basic | `01_Source_Supplier_Master.xlsx` (202 rows) | `02_Destination_GRN.xlsx` (600 rows) | `03_Supplier_Name_Mapping_Corrected.xlsx` (63 rows) |
| Larger realistic synthetic | `01_Realistic_Source_Suppliers.xlsx` (625 rows) | `02_Realistic_Destination_GRN.xlsx` (10,000 rows) | `03_Realistic_Supplier_Mapping.xlsx` (250 rows) |

For both datasets, select the six example columns in section 4.2, use header row 1 and leave overwrite disabled.

### 7.1 Basic dataset baseline

The earlier 600-row workflow was designed to contain 39 unresolved records: 27 unmatched, 6 ambiguous and 6 other unresolved (missing source/comparison values). These are expected exceptions, not necessarily an application defect.

### 7.2 Larger dataset target

| Outcome | Expected records |
|---|---:|
| Exact matches | 7,650 |
| Mapping matches | 2,200 |
| Existing values preserved | 100 |
| Unresolved | 50 |
| Total | 10,000 |

Expected match rate: 98.5% of all destination rows (9,850 matches). Expected populated targets: 9,950 including preserved existing values. The 50 unresolved test rows include unmatched suppliers, conflicting source values, missing source values, conflicting mappings and missing comparison keys. These are dataset design targets; compare with the actual local report before declaring acceptance.

### 7.3 Browser acceptance checklist

- [ ] Application starts on localhost and both workflow screens render correctly.
- [ ] Upload all three files and select the six columns.
- [ ] One Confirm & Process Migration click opens the export screen.
- [ ] Generate button works without a separate acknowledgement checkbox.
- [ ] Both Excel files download and open correctly.
- [ ] Repeated suppliers receive consistent codes and leading zeros are preserved.
- [ ] Unresolved and protected records remain unchanged.
- [ ] Invalid output names and blocking errors prevent generation.
- [ ] Changing a workbook or selected column invalidates stale output.
- [ ] Sidebar navigation retains valid session data without duplicate processing.
- [ ] Clear All Session Data resets the application without deleting downloaded files.
- [ ] No unexpected company data files, database files or persistent logs are written.

## 8. Privacy and security

### 8.1 Local server configuration

Check the committed `.streamlit/config.toml` against the intended configuration below. Do not replace existing approved theme or other settings unnecessarily.

```toml
[server]
address = "127.0.0.1"
port = 8501
headless = true
enableCORS = true
enableXsrfProtection = true
maxUploadSize = 200

[browser]
gatherUsageStats = false

[client]
showErrorDetails = "none"
```

The value for `showErrorDetails` must be compatible with the installed Streamlit version. Check the effective configuration with `python -m streamlit config show`. Local settings may be overridden by environment variables or command-line arguments. Verify the actual listening address from another PowerShell terminal while the server runs:

```powershell
Get-NetTCPConnection -LocalPort 8501 -State Listen |
    Select-Object LocalAddress, LocalPort, OwningProcess
Invoke-WebRequest -UseBasicParsing http://127.0.0.1:8501/_stcore/health
```

Expected: the application's listener is bound to `127.0.0.1`, not `0.0.0.0` or a LAN address, and the health endpoint responds successfully. Do not expose this app through a reverse proxy, tunnel or shared network without a separately approved security design.

### 8.2 Data handling rules

- No persistent migration database is required. Application logging is configured to suppress persistent and external application log handlers.
- Uploaded data and generated outputs are intended to remain in the current session until reset, cleanup or session termination.
- Disable Streamlit usage telemetry and avoid global caching of company workbook data.
- Never commit input/output workbooks, reports, raw exception traces containing company data, credentials or real account codes.
- Do not use real company records in screenshots, issue reports, tests or public AI tools without authorization.
- Session cleanup removes application references; it is not secure RAM erasure, disk wiping, or a guarantee of immediate framework-level upload/download cache destruction.
- Localhost binding is not authentication or a complete network-egress restriction. OS access, disk encryption, browser downloads, endpoint protection and company retention policy remain relevant.
- Old logs, backups or downloaded files are not automatically deleted. Handle them according to company policy.

## 9. Troubleshooting

| Problem | What to check |
|---|---|
| `python` or `git` not recognized | Install approved software and reopen PowerShell; verify PATH |
| `ModuleNotFoundError` | Activate the correct `.venv`, install `requirements.txt`, run `python -m pip check` |
| Activation blocked | Use `.venv\Scripts\python.exe` directly or contact IT |
| Port 8501 already in use | Stop the previous instance; check `Get-NetTCPConnection -LocalPort 8501` |
| Application does not start | Run from repository root, check dependencies and syntax; use synthetic inputs for debugging |
| Workbook not accepted | Check extension, password/encryption, file size, supported Excel package features and file integrity |
| Wrong columns displayed | Select correct worksheet and header row; inspect preview |
| Confirm button disabled | All three worksheets must be ready, all six columns selected, no pending replacement |
| Target cells remain empty | Check Unmatched Records, Ambiguous Records and Review Required worksheets |
| Supplier repeats across many rows | Expected in GRNs; check whether source codes actually conflict |
| Leading zero missing | Check original source cell value/type; Excel may have already removed zeros |
| Generate button unavailable | Resolve blocking validation issues or invalid filenames |
| Export fails | Check report consistency, workbook feature support and final validation; do not bypass exporter protections |
| Slow processing | Check workbook used range, row/column count, RAM and unnecessary formulas; keep optional previews/reports closed or unloaded |
| Uploaded files lost after refresh | Session data is not permanent; upload again after session loss or server restart |
| Generic unexpected error | Use synthetic reproduction and share sanitized error details with maintainer |
| `missing ScriptRunContext` during command-line imports | Can be expected when importing Streamlit modules outside the app; investigate if browser functionality fails |

If a correction causes a regression, stop the server, restore the last approved source revision and rerun the tests. Do not overwrite or discard company working files.

## 10. Project architecture

The following tree describes the developed module layout. Check the actual repository for additional files and current names before modifying it.

```text
matcher/
├── app.py                         # Main navigation, session controls
├── README.md                      # This manual
├── requirements.txt               # Approved dependencies
├── .gitignore                     # Exclude private/local artifacts
├── .streamlit/
│   └── config.toml                # Local server settings
├── config/
│   └── settings.py                # Shared configuration
├── pages/
│   └── excel_matching.py          # Two-screen application workflow
├── core/
│   ├── excel_reader.py            # Workbook inspection and parsing
│   ├── name_matcher.py            # Normalization and exact lookup
│   ├── mapping_engine.py          # Mapping fallback and row decisions
│   ├── validator.py               # Validation and export authorization
│   ├── match_report.py            # Detailed audit report model
│   ├── exporter.py                # Verified Excel workbook generation
│   ├── matching_configuration.py # Configuration construction/checks
│   ├── migration_execution.py     # Execute and retain migration results
│   ├── results_dashboard.py        # Report retrieval and detailed UI
│   ├── export_interface.py        # Filename controls and downloads
│   ├── privacy_manager.py         # Logging policy and storage diagnostics
│   └── workflow_automation.py     # Earlier automation controller; retained
├── tests/                         # Backend regression tests
├── sample_data/                   # Approved synthetic fixtures only
├── reports/                       # Local/private; do not commit output
└── logs/                          # Local/private; no new persistent logs intended
```

The simplified page invokes existing backend functions directly. The earlier guided-workflow controller can remain in the source tree for compatibility but is not required by the current two-screen flow. Separate Manual Mode was removed from that page during simplification.

### 10.1 Processing architecture

```mermaid
flowchart LR
    A[Three Excel workbooks] --> B[Workbook reader]
    B --> C[Column selection and configuration]
    C --> D[Pre-validation]
    D --> E[Exact and mapping engine]
    E --> F[Post-validation]
    F --> G[Matching report]
    G --> H[Export authorization]
    H --> I[Verified exporter]
    I --> J[Updated workbook]
    I --> K[Audit workbook]
```

Keep UI changes separate from matching, validation and export rules. On genuine input changes, invalidate all dependent results. Do not make export eligibility depend solely on a UI checkbox or button state. Use current verified execution/report context and keep duplicate-execution protection intact.

## 11. Developer verification

From the project root with the virtual environment active:

```powershell
python -m py_compile app.py pages/excel_matching.py core/export_interface.py
python -c "from pages.excel_matching import render_excel_matching; from core.export_interface import render_export_interface; print('Imports OK')"
python -m pytest tests/ -q -W error
```

The established backend suite previously reported **272 passing tests** (22 reader, 40 exact matching, 50 mapping, 50 validator, 50 report, 60 exporter). Treat this as a historical baseline, not a guarantee about a new checkout. Tests may increase as features are added. Run the complete browser acceptance checklist as well: backend tests do not establish Streamlit widget lifecycle or end-to-end UI correctness.

Use only synthetic fixtures. Add tests for new behaviour, preserve existing tests and do not suppress warnings just to obtain a passing result. For performance tests, record input file sizes, row counts, elapsed processing/export time, memory usage and observed output counts. Test on representative team hardware.

## 12. Git repository and team collaboration

### 12.1 Maintainer: prepare the repository before first push

1. Create a private repository using the company-approved Git hosting service. Grant access only to authorized team members.
2. Confirm that source code and third-party dependencies are approved for sharing. Do not choose a public/open-source license without authorization.
3. Commit a tested dependency manifest (`requirements.txt`) from the approved environment. If generating one from `pip freeze`, inspect it for local paths, unrelated packages, private index URLs and credentials before committing.
4. Save this `README.md` in the repository root. Create or merge the `.gitignore` below **before staging anything**.
5. Keep approved synthetic fixtures separate from confidential workbooks. Review staged file names and content before every push.

Suggested conservative `.gitignore` (adapt to your repository):

```gitignore
# Python and virtual environments
.venv/
venv/
__pycache__/
*.py[cod]
.pytest_cache/
.coverage
htmlcov/
build/
dist/
*.egg-info/

# Local IDE and OS files
.vscode/
.idea/
.DS_Store
Thumbs.db

# Secrets and local settings
.env
.env.*
.streamlit/secrets.toml
*.pem
*.key

# Private working data and generated outputs
logs/
reports/
data/
backups/
exports/
*.log
*.log.*
*.db
*.sqlite
*.sqlite3
*.sqlite*
*.db-wal
*.db-shm
*.xlsx
*.xlsm
*.xls
*.csv
*.bak
*.zip
~$*
```

This intentionally ignores all Excel/CSV files by default, including synthetic fixtures. To distribute an approved synthetic dataset, explicitly add narrowly scoped exceptions for the reviewed files under `sample_data/`, or distribute them through the approved internal file-sharing service. Do not broadly unignore all spreadsheets. Keep `.streamlit/config.toml` tracked if it contains only approved non-secret settings.

For a new, uninitialized local repository (replace the remote placeholder):

```powershell
git init
git branch -M main
git remote add origin <PRIVATE_REPOSITORY_URL>
git status --short
```

Stage reviewed files explicitly, adjusting paths to match the actual repository:

```powershell
git add README.md .gitignore app.py requirements.txt .streamlit/config.toml
git add config/ core/ pages/ tests/
git diff --cached --name-only
git diff --cached --stat
git diff --cached
```

Only after reviewing the staged content and running the acceptance tests:

```powershell
git commit -m "Add local ERP Matcher application and user guide"
git push -u origin main
```

If the remote already contains commits, clone it and integrate the source using the organization's normal branch/merge process instead of force-pushing. Never force-push over another team member's work.

**Important:** `.gitignore` does not remove previously tracked files or purge Git history. Check `git ls-files` and the repository history before publishing. If confidential material or secrets have already been committed, stop sharing, notify the relevant IT/security owner, rotate exposed credentials and follow the approved history-remediation process.

### 12.2 Team member: update an existing clone

Stop the running application and save any required output files first. From the repository root:

```powershell
git status
git pull --ff-only
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m pip check
python -m streamlit run app.py
```

If local changes or divergent branches prevent an update, resolve them with the maintainer; do not blindly discard them.

### 12.3 Developer: propose a change

```powershell
git switch -c feature/short-description
# Make and test the change using synthetic data.
python -m pytest tests/ -q -W error
git status --short
# Stage only the reviewed files you changed.
git add <REVIEWED_FILE_PATH>
git diff --cached
git commit -m "Describe the change"
git push -u origin feature/short-description
```

Open a pull request using the hosting service, describe changes, include actual test results and obtain review before merging. Use sanitized screenshots or test data when reporting issues. Avoid committing local `.bak` files from development iterations.

## 13. Limitations and release checklist

- This is an Excel migration assistant, not a live ERPNext connector, accounting reconciliation engine or replacement for business approval.
- Default upload limit is 200 MB per file; the reader also has row, column, expanded-package and scanned-cell limits. The workbook may require substantially more RAM than its compressed file size.
- Workbook formatting and supported structures are preserved subject to exporter verification; not all advanced Excel features are supported. Formula cached values and recalculation behaviour may differ. Verify macro-enabled and complex workbooks separately.
- No fuzzy matching or guessed identifiers. The current workflow requires all three workbooks with usable data; support for an optional or header-only mapping workbook is not assumed.
- The simplified interface uses default validation options. Changes to duplicate severity, optional advanced validation controls, large-workbook benchmarks, final ERPNext import acceptance and packaging should be treated as pending until verified by the maintainer.
- Repeated successful generation requests for the same current export context should reuse verified results; edits require regeneration. Browser refresh/restart can lose session state.

Before distributing a release, verify the latest source imports, dependency installation on a clean teammate machine, localhost security, full backend regression suite, both sample migrations, export/download integrity, session cleanup and a representative ERPNext test import. Record the approved commit/tag and actual test results in the release notes.

### Support

Contact the internal ERP / IT project maintainer through the approved team channel. Include the repository commit, Python and Streamlit versions, steps to reproduce, sanitized validation messages and a synthetic example. Do not attach confidential company workbooks to Git issues.

---

**ERP Matcher | Internal ERP data migration utility**

Documentation describes the agreed two-screen workflow and established module contracts. Exact dependency pins, latest source implementation and release acceptance must be verified against the actual repository by the maintainer.
