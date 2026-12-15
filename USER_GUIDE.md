# ERP Data Matcher V3 — Team User Guide

**Internal use | Employee installation and operating manual**

Use ERP Data Matcher to prepare and compare Excel records during ERP migration. It runs on your own computer and does not directly change ePromise or ERPNext records. All examples below are fictional. For technical details, see [README.md](README.md).

## Contents

- [1. Quick start](#1-quick-start)
- [2. First-time installation](#2-first-time-installation)
- [3. Daily use and updates](#3-daily-use-and-updates)
- [4. Prepare your Excel files](#4-prepare-your-excel-files)
- [5. VLOOKUP Migration](#5-vlookup-migration)
- [6. General Migration](#6-general-migration)
- [7. Data Comparison](#7-data-comparison)
- [8. Review and save reports](#8-review-and-save-reports)
- [9. Finish securely](#9-finish-securely)
- [10. Troubleshooting](#10-troubleshooting)
- [11. Contact IT](#11-contact-it)

## 1. Quick start

| When | What to do |
|---|---|
| First time | Obtain the approved application files and run `Install_ERP_Matcher.bat`. |
| Every day | Double-click `Launch_ERP_Matcher.bat`. |
| New approved update | Save outputs, stop the app, run `Update_ERP_Matcher.bat`, then launch again. |
| Finished working | Download needed outputs, confirm Clear All Session Data and stop the app. |

Choose the correct module before uploading:

| Your task | Module |
|---|---|
| Fill missing supplier codes in an existing GRN sheet | VLOOKUP Migration |
| Transfer an entire employee list into an empty ERPNext template | General Migration |
| Check whether old and new PO, GRN or account records agree | Data Comparison |

## 2. First-time installation

### Requirements

Use an IT-approved Windows 10/11 computer, Python 3.14.x, Git for repository access, and a modern browser. The tested development Python version is 3.14.10. Excel is recommended for preparing and reviewing files. Allow sufficient RAM and free disk space. Installation and updates need access to approved package sources and, for Git clones, GitHub.

### Obtain the application

Ask IT for access to the private V3 repository. Use your own approved Git credentials. Never share another user's password or access token.

If IT has already provided a complete application folder, skip cloning and proceed to installation. Otherwise open PowerShell and run:

```powershell
New-Item -ItemType Directory -Path C:\erp -Force | Out-Null
Set-Location C:\erp
git clone --branch feature/data-comparison https://github.com/nvailabs/ERP-Data-Matcher-V3.git matcher
Set-Location matcher
```

The commands assume a new `C:\erp\matcher` folder. Do not overwrite an existing folder. Stop if cloning fails. Ask IT for a different approved path if necessary. The current verified deployment branch is `feature/data-comparison`; follow any later approved release instructions from IT.

### Install

1. Open the application folder containing `app.py` and the three batch files.
2. Double-click `Install_ERP_Matcher.bat`.
3. Allow dependency installation to complete; do not close the window while it is working.
4. Confirm that the installation success message appears.
5. Double-click `Launch_ERP_Matcher.bat`.

The installer manages a local `.venv` environment. VS Code and manual virtual-environment activation are not needed. If installation fails, contact IT rather than deleting the environment or changing dependency versions.

An approved source package can be installed without GitHub access; however, the Git updater requires an authenticated Git clone. Ask IT how packaged installations receive updates.

## 3. Daily use and updates

### Launch

Double-click `Launch_ERP_Matcher.bat`. Open <http://127.0.0.1:8501> if the browser does not open automatically. Keep the command window open while using the app. Select your module from the sidebar. The dashboard summarizes current-session activity, not a permanent record of jobs.

Normal Excel processing does not require an internet connection. Do not expose the local server to other computers or change its address.

### Receive an update

When IT announces an approved update:

1. Download all required workbooks and reports.
2. Clear application session data and stop the server with `Ctrl+C` in its terminal (confirm termination if prompted).
3. Double-click `Update_ERP_Matcher.bat` in the same application folder.
4. Authenticate to GitHub if requested. Confirm the update success message.
5. Double-click `Launch_ERP_Matcher.bat` again.

Do not clone again for ordinary updates. The updater fetches the published branch, checks local changes, applies a fast-forward-only update and verifies dependencies. It refuses unsafe updates. Do not force-reset, discard files or switch branches to bypass a rejection. If dependency installation fails, source changes may already have been applied; contact IT and rerun the installer after the problem is resolved.

Updates are manual. Automatic update checking and notifications are not currently implemented.

## 4. Prepare your Excel files

- Use `.xlsx` or `.xlsm` where accepted by the selected module. Convert unsupported `.xls` or CSV inputs to supported Excel workbooks. General Migration output and Data Comparison reports use `.xlsx`.
- Keep the originals unchanged. Work on approved copies outside the application repository.
- Use unique, nonempty column headers. The default header is row 1, with data starting at row 2. Select the actual worksheet and header/data rows when different.
- Store identifiers such as `000125401` as Excel Text before entering them. Changing formatting after zeros or precision have been lost does not recover the original data.
- Check dates, amounts, blank rows, formulas, errors, merged cells and workbook structure. Use clean supported copies if required.
- Confirm that mapping relationships and source values are approved by the responsible business owner.

The configured upload limit is 200 MB per file, but reader and report limits also apply. Compressed workbook size is not a reliable estimate of memory needs. Maximum production capacity has not been established; use smaller approved batches if needed without splitting related voucher records or losing reconciliation coverage.

## 5. VLOOKUP Migration

**Purpose:** Retrieve an authoritative value from a source workbook and populate a selected field in an existing destination workbook. Direct normalized matching has priority; name mapping is a fallback. This is not fuzzy matching.

### Example: populate GRN supplier account codes

Create three synthetic workbooks with the following headers and rows.

Source workbook (`Source.xlsx`):

| Supplier Name | Account Code |
|---|---|
| Atlas Steel Trading LLC | 000125401 |
| Horizon Electrical Supplies LLC | 000125402 |

Destination workbook (`Destination.xlsx`):

| GRN Number | Supplier | Supplier Account Code |
|---|---|---|
| GRN-001 | Atlas Steel Trading LLC | |
| GRN-002 | Horizon Electrical | |
| GRN-003 | Atlas Steel Trading LLC | |
| GRN-004 | Unknown Vendor LLC | |

Mapping workbook (`Mapping.xlsx`):

| Old Supplier Name | New Supplier Name |
|---|---|
| Horizon Electrical | Horizon Electrical Supplies LLC |

In this example, the mapping Old value is the destination-side alias and the New value is the source-side canonical name. These labels do not necessarily refer to chronological ERP versions. Select by the actual relationship. The retrieved account code comes from the Source, not the Mapping workbook.

### Run the migration

1. Select **VLOOKUP Migration** from the sidebar.
2. Upload Source, Destination and Mapping. The documented workflow uses all three files.
3. Select the correct worksheets and header rows; check their readiness and previews.
4. Configure the six fields below.

| Selection | Example |
|---|---|
| Source comparison | Supplier Name |
| Source retrieval | Account Code |
| Destination comparison | Supplier |
| Destination target | Supplier Account Code |
| Mapping old value | Old Supplier Name |
| Mapping new value | New Supplier Name |

5. Leave **Overwrite existing destination values** disabled unless the business owner explicitly approves replacement.
6. Click **Confirm & Process Migration**. Review the export screen after processing.
7. Review warnings and choose distinct output filenames.
8. Click **Generate Verified Excel Files**. This acknowledges nonblocking warnings in this module; blocking errors cannot be bypassed.
9. Download Updated Excel and Matching Report. Open both and review the affected rows.

### Expected result

| GRN Number | Retrieved account code | Outcome |
|---|---|---|
| GRN-001 | 000125401 | Exact match |
| GRN-002 | 000125402 | Mapping match |
| GRN-003 | 000125401 | Exact match |
| GRN-004 | (blank) | Unmatched |

Expected: two exact matches, one mapping match, one unmatched record. Repeated destination suppliers are normal. Conflicting source values or mapping relationships require review; the app does not guess. Protected formula/error cells and existing values (by default) remain unchanged. An unresolved blank stays blank.

## 6. General Migration

**Purpose:** Transfer an entire source dataset into an existing empty ERPNext import template. Use this when creating a new import workbook, not when filling a few cells in existing destination records.

### Example: employee master transfer

Source workbook:

| emp_code | emp_name | department |
|---|---|---|
| 000101 | Sample Employee A | Procurement |
| 000102 | Sample Employee B | Accounts |
| 000103 | Sample Employee C | Sales |

Illustrative empty destination template headers:

| Employee Code | Employee Name | Department |
|---|---|---|

Use the actual approved ERPNext template, including required fields and its correct header/data rows. These sample headers are illustrative, not a complete ERPNext import schema.

### Run the migration

1. Select **General Migration**.
2. Upload the source workbook and empty destination template.
3. Select the correct worksheets and header/data rows.
4. Configure source-to-destination field mappings using the module's mapping interface.

| Source field | Destination field |
|---|---|
| emp_code | Employee Code |
| emp_name | Employee Name |
| department | Department |

5. Validate the mapping and correct blocking findings.
6. Execute migration and review the record counts and available findings.
7. Download the generated XLSX workbook and any available migration report.

### Expected result

| Employee Code | Employee Name | Department |
|---|---|---|
| 000101 | Sample Employee A | Procurement |
| 000102 | Sample Employee B | Accounts |
| 000103 | Sample Employee C | Sales |

Expected: three migrated rows for this simple complete mapping. Check all required fields, links and data types before importing. Existing template data overwrite is disabled. If a template uses unsupported structures, request a clean approved template rather than bypassing checks or removing mandatory fields.

## 7. Data Comparison

**Purpose:** Identify differences between Old and New ERP exports without changing the inputs. Compare all records in selected worksheets or a particular voucher. Only mapped fields are compared; matching fields are chosen separately.

### A. Sheet Comparison example

Old workbook:

| vr_no | amount | remarks |
|---|---:|---|
| GRN-001 | 100.00 | Old note |
| GRN-002 | 200.00 | Old note |
| GRN-003 | 300.00 | Old note |

New workbook:

| Voucher ID | Amount | Notes |
|---|---:|---|
| GRN-002 | 201.00 | New note |
| GRN-001 | 100.00 | New note |
| GRN-004 | 400.00 | New note |

Mapping workbook (field/header names, not individual data values):

| Old field (A) | New field (B) |
|---|---|
| amount | Amount |

1. Select **Data Comparison** and upload Old, New and Mapping.
2. Confirm worksheets and header/data rows. Single-sheet inputs are selected automatically.
3. Select `vr_no` as the Old matching field and `Voucher ID` as the New matching field.
4. Choose **Sheet Comparison**. Keep strict mapping enabled and comparison type Exact for this example. Use consistent numeric cell types for amounts in both workbooks.
5. Run comparison and review independent integrity verification and record results.
6. Inspect paired original rows and the physical Excel row references. Filter differences if needed.

Expected:

| Voucher | Outcome | Explanation |
|---|---|---|
| GRN-001 | Matched | 100.00 equals 100.00 |
| GRN-002 | Mismatched | 200.00 vs 201.00 |
| GRN-003 | Missing in New | Old only |
| GRN-004 | Extra in New | New only |

Expected counts: one matched, one mismatched, one missing, one extra. Old and New each contain three records. Notes differ but are unmapped, so they do not affect the result.

### B. Voucher Comparison example

Use this mode when one transaction has multiple item lines. For example, compare PO-001 in the following sheets.

Old workbook:

| vr_no | line_id | item_code | amount |
|---|---|---|---:|
| PO-001 | L01 | 000001 | 100.00 |
| PO-001 | L02 | 000001 | 200.00 |
| PO-002 | L01 | 000002 | 50.00 |

New workbook:

| Voucher ID | Line ID | Item Code | Amount |
|---|---|---|---:|
| PO-001 | L02 | 000001 | 210.00 |
| PO-001 | L01 | 000001 | 100.00 |
| PO-002 | L01 | 000002 | 50.00 |

Mapping workbook:

| Old field | New field |
|---|---|
| line_id | Line ID |
| item_code | Item Code |
| amount | Amount |

1. Upload the three workbooks and choose `vr_no` / `Voucher ID` as primary matching fields.
2. Choose **Voucher Comparison** and select PO-001.
3. In advanced settings, configure item identity `item_code` / `Item Code` and line identity `line_id` / `Line ID` to distinguish repeated items. Keep identifiers Exact.
4. If a financial total comparison is required, configure Amount as Numeric with zero tolerance and SUM aggregation. Keep amounts numeric in both files for this example.
5. Leave parent-ID inheritance disabled because every line has a voucher ID.
6. Run and review results and integrity checks.

Expected selected voucher: L01 matched, L02 mismatched, no missing or extra lines. Old total 300.00; New total 310.00; New minus Old = +10.00 when SUM is configured. PO-002 is outside the selected comparison scope; its two original rows must still be accounted for as unselected. Row order does not define correspondence.

### C. Understand comparison outcomes

| Status | What it means | Action |
|---|---|---|
| Matched | Mapped values agree | Review as required |
| Within tolerance | Difference is within an explicitly configured tolerance | Confirm tolerance is business-approved |
| Mismatched | Mapped values differ | Investigate source and destination |
| Missing in New | Old record has no New counterpart | Check migration completeness |
| Extra in New | New record has no Old counterpart | Check additional records |
| Ambiguous | Reliable pairing could not be established | Supply approved distinguishing keys or investigate |
| Not comparable | Protected or incompatible values prevent reliable comparison | Review data types, formulas and errors |

Red highlights mismatches, amber highlights tolerance differences and violet highlights not-comparable fields. An unmatched row has no counterpart. Unmapped fields may be displayed for context without being compared. Review unassigned records as well as selected results.

Exact is the default. Numeric comparison and tolerance should be used only for genuine quantities or amounts, not leading-zero identifiers. Enable inheritance of blank voucher IDs only when the actual source structure supports it. Do not select arbitrary duplicate pairs just to obtain a match.

### D. Generate a verified comparison report

Independent integrity verification confirms the reliability and accounting of the comparison, not that all business values agree. A verified comparison may contain genuine mismatches. If integrity verification fails, export is blocked.

Review the export acknowledgement, generate the verified Excel report and download it after successful reopen verification. The report can include all original data, including unmapped columns and records from unselected vouchers. Do not assume that a filtered preview limits the exported confidential content.

## 8. Review and save reports

| Module | Expected output |
|---|---|
| VLOOKUP Migration | Updated destination workbook and matching audit report |
| General Migration | Generated XLSX template and available migration findings/report |
| Data Comparison | Independently verified XLSX comparison report |

Save downloads in approved company storage outside the application repository. Use clear filenames that do not overwrite originals. Use the report's Excel row references to identify affected records. Review both summary and detailed findings, not just the overall match rate.

Before importing into ERPNext:

- Reconcile source, destination and output counts; investigate unmatched, ambiguous, missing and extra records.
- Check identifiers, leading zeros, dates, financial totals, required fields and ERPNext links.
- Review protected cells and unresolved warnings. Correct authoritative inputs and rerun rather than guessing values.
- Test in an approved non-production ERPNext environment and obtain business-owner approval before production import.

Successful export is not a guarantee of ERPNext import acceptance or business correctness. The application does not perform the ERPNext import itself.

## 9. Finish securely

1. Download and save the reports you need.
2. Use **Clear All Session Data** from the sidebar and confirm. This clears working data for all modules, not just the current page.
3. Inspect Settings privacy diagnostics and verify that working data and upload counts are empty.
4. Stop the application using `Ctrl+C` in the terminal; confirm if prompted. Close the browser tab.

Normal processing is local and session-based, with telemetry disabled in the approved configuration. There is no intended permanent application migration database or automatic permanent report storage. Do not commit confidential inputs, outputs or credentials to Git, even in a private repository. Do not share real records in support screenshots or issue reports.

Session cleanup does not delete your originals or downloaded reports, securely erase RAM or guarantee removal of OS/browser caches. Temporary files may remain after abnormal termination. Follow company retention, disk encryption and endpoint-security policies. Localhost is not a substitute for OS access controls.

## 10. Troubleshooting

| Problem | Recommended action |
|---|---|
| Python or Git not recognized | Ask IT to install approved versions and reopen the terminal. |
| Private repository access denied | Confirm authorized access and authenticate with your own account. |
| Installation fails | Stop the app, check Python 3.14.x and connectivity to approved package sources; contact IT. |
| Launcher says installation required | Run the installer again after resolving errors. Never fabricate the readiness marker. |
| Port 8501 already in use | Check whether your app is already running. Stop the known instance; ask IT if another process owns the port. |
| Browser does not open | Open http://127.0.0.1:8501 manually while the launcher is running. |
| Updater rejects local changes | Do not discard or force-reset files. Ask IT to review the working tree. |
| Updater rejects branch or remote | Contact IT to verify the approved deployment branch and repository. |
| Update installation fails | Contact IT; source may already be updated. Resolve the failure and rerun the installer. |
| Excel file rejected | Check extension, encryption, corruption, workbook features and size. |
| Wrong headers appear | Check worksheet and physical header/data rows. |
| VLOOKUP target remains blank | Review unmatched, ambiguous and missing-source findings; check mapping direction. |
| General Migration blocked | Check that the destination template is empty and supported, and mappings are valid. |
| Data Comparison shows missing/extra rows unexpectedly | Check primary keys, text/numeric types, leading zeros and selected scope. |
| Repeated item codes are ambiguous | Use approved line identity fields; never force arbitrary matches. |
| Comparison report unavailable | Review integrity checks, mapping findings and capacity limits; do not bypass verification. |
| Leading zeros or precision lost | Check the original source values; Excel may already have removed them. |
| Processing is slow | Reduce unnecessary used ranges and use manageable approved batches, keeping related transactions together. |
| Data disappeared after restart | Session data is temporary. Upload files again from approved storage. |
| Unexpected error | Stop, save any required available outputs, and reproduce using synthetic inputs for IT. |

## 11. Contact IT

Use the approved internal ERP/IT support channel. Provide the module name, steps to reproduce, sanitized error message, installed version or Git commit, and a small fictional example. Never attach confidential workbooks or credentials to Git issues or public services.

If IT requests diagnostic information, open PowerShell in the application folder and run:

```powershell
git rev-parse --short HEAD
& ".\.venv\Scripts\python.exe" --version
& ".\.venv\Scripts\python.exe" -m pip check
```

For a non-Git package, ask IT for the package release identifier instead of the Git command. Do not change source files or dependency versions for troubleshooting without authorization.

---

**ERP Data Matcher V3 | Internal team user guide**

Deployment instructions reflect the verified V3 branch as of checkpoint `ce46920`. Follow the maintainer's instructions if the approved release branch changes. For developer verification and architecture, see [README.md](README.md).
