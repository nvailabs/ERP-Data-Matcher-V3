# ERP Data Matcher — Team Installation and Usage Guide

**Baseline release:** V3.0.0 | **Maintainer:** NVAI Labs, Nael General Contracting LLC  
**Audience:** Authorized Windows users and IT support  
**Repository:** https://github.com/nvailabs/ERP-Data-Matcher-V3 (private)

This guide takes a new employee from installation to daily desktop usage and future updates. The application supports VLOOKUP Migration, General Migration, and Data Comparison (Sheet and Voucher modes). Excel processing runs locally. No VS Code, ChatGPT, API key, or manual virtual environment activation is needed.

## 1. Before installation

- Use an IT-approved Windows computer and your own Windows user account.
- Ask NVAI Labs to grant your individual GitHub account access to the private repository. Accept the invitation and use read-only access where supported.
- Install Python 3.14.x (3.14.10 was used for V3.0.0 acceptance testing) and Git for Windows. Use approved installers from [Python](https://www.python.org/downloads/) and [Git](https://git-scm.com/download/win).
- Ensure Python and Git are available in a newly opened PowerShell window. A browser such as Edge or Chrome is required.
- Internet access is required for cloning, installing packages and updating. Normal local processing can work offline after installation.
- Keep any older ERP Matcher project intact. Stop its running application before starting V3 because both normally use port 8501.
- Keep confidential Excel inputs and downloads outside the Git repository in approved company storage.

Open **Windows PowerShell** from the Start menu and run:

```powershell
python --version
git --version
```

Expected: Python 3.14.x and a Git version number. If either command fails, ask IT to correct the installation or PATH and reopen PowerShell. Do not change organizational security policies.

## 2. Clone the production repository (one time)

Choose a writable installation location. The example below uses your Windows user profile, avoiding a requirement to create folders at the root of C:. You may choose another approved location. Do not move the installed folder later without recreating the shortcut and checking the virtual environment.

```powershell
$parent = Join-Path $env:USERPROFILE 'ERP'
$root = Join-Path $parent 'ERP-Data-Matcher-V3'
New-Item -ItemType Directory -Path $parent -Force | Out-Null
if (Test-Path -LiteralPath $root) {
    throw 'Destination already exists. Ask IT to inspect it before cloning.'
}
git clone --branch main --single-branch https://github.com/nvailabs/ERP-Data-Matcher-V3.git $root
if ($LASTEXITCODE -ne 0) { throw 'Clone failed. Check GitHub access.' }
Set-Location -LiteralPath $root
git branch --show-current
git status
```

Complete GitHub authentication if prompted, using your own authorized account. Never share administrator credentials or tokens. Expected: branch `main` and a clean working tree. The updater follows `main`, so do not check out a release tag or development branch for daily use.

## 3. Install the application (one time)

From the cloned project folder, run:

```powershell
.\Install_ERP_Matcher.bat /nopause
if ($LASTEXITCODE -ne 0) { throw 'Installation failed. Contact NVAI Labs.' }
Test-Path '.venv\Scripts\python.exe'
Test-Path '.venv\erp_matcher.ready'
& '.\.venv\Scripts\python.exe' --version
& '.\.venv\Scripts\python.exe' -m pip check
```

Expected: both path checks return `True`, Python reports 3.14.x, and pip reports `No broken requirements found.` The installer creates the local virtual environment, installs the project's dependencies, and checks readiness. Do not create the readiness marker manually or copy another computer's virtual environment.

Check the installed application version:

```powershell
& '.\.venv\Scripts\python.exe' -c "from config.settings import APP_NAME, APP_VERSION; print(APP_NAME, APP_VERSION)"
```

V3.0.0 is the initial stable baseline; later approved releases may report a newer version.

## 4. Launch and check the application

```powershell
.\Launch_ERP_Matcher.bat
```

The application should open in your browser at http://127.0.0.1:8501. If the browser does not open automatically, enter that address manually. Confirm that VLOOKUP Migration, General Migration and Data Comparison are accessible. Use synthetic test workbooks for the initial smoke test and verify that the generated Excel files open correctly.

To stop the application, save required outputs, clear session data, then press Ctrl+C in the launcher console. Closing the browser alone does not stop the server.

## 5. Create the desktop shortcut (one time)

Stop the application first. In PowerShell, make sure you are inside the actual project folder (the folder containing `Launch_ERP_Matcher.bat`). If you used the example location above, you can return to it with:

```powershell
Set-Location -LiteralPath (Join-Path $env:USERPROFILE 'ERP\ERP-Data-Matcher-V3')
```

If you cloned elsewhere, open the project folder in File Explorer, type `powershell` in its address bar and press Enter. Run `Get-Location` to confirm the folder. Then copy and paste the complete block below. It detects the current project location automatically and uses the current user's real Desktop location, including redirected desktops.

```powershell
$ErrorActionPreference = 'Stop'
$root = (Get-Location).Path
$launcher = Join-Path $root 'Launch_ERP_Matcher.bat'
if (-not (Test-Path -LiteralPath $launcher -PathType Leaf)) {
    throw 'Open PowerShell inside the installed project folder.'
}
if (-not (Test-Path -LiteralPath (Join-Path $root '.venv\erp_matcher.ready') -PathType Leaf)) {
    throw 'Complete the application installation first.'
}
$desktop = [Environment]::GetFolderPath('DesktopDirectory')
if (-not (Test-Path -LiteralPath $desktop -PathType Container)) {
    throw 'Desktop folder unavailable. Contact IT.'
}
$path = Join-Path $desktop 'ERP Data Matcher V3.lnk'
$wsh = New-Object -ComObject WScript.Shell
if (Test-Path -LiteralPath $path) {
    $existing = $wsh.CreateShortcut($path)
    if ($existing.TargetPath -ne $launcher) {
        throw 'A shortcut with this name points elsewhere. Ask IT to review it.'
    }
}
$shortcut = $wsh.CreateShortcut($path)
$shortcut.TargetPath = $launcher
$shortcut.WorkingDirectory = $root
$shortcut.Description = 'ERP Data Matcher V3'
$shortcut.IconLocation = "$env:SystemRoot\System32\shell32.dll,0"
$shortcut.Save()
if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
    throw 'Shortcut was not created.'
}
Write-Host "Desktop shortcut created: $path" -ForegroundColor Green
```

This creates a standard Windows shortcut, not a custom icon asset. It does not modify the repository or Python source code. The existing launcher invokes the installed virtual environment directly; no `Activate.ps1` or execution policy change is needed.

Close PowerShell and VS Code (if open). Double-click **ERP Data Matcher V3** on the desktop. Verify that the application opens independently. Keep its launcher console running while using the application.

## 6. Daily usage

1. Double-click the desktop shortcut.
2. Select the required module.
3. Upload the relevant Excel workbooks and mapping file, configure matching fields and columns, and process the data.
4. Review validation results, unmatched records, mismatches and warnings.
5. Generate and download verified Excel outputs to approved company storage. Review and obtain business approval before importing into ERPNext.
6. Use **Clear All Session Data** when finished, then stop the application with Ctrl+C in the launcher console.

Session cleanup does not delete downloaded files or guarantee secure erasure of memory or temporary operating system files. Follow company retention and endpoint security policies.

## 7. Receive future updates

Updates are manual. When NVAI Labs announces an approved release:

1. Save required reports, clear session data and stop the application (including the launcher console).
2. Open the installed project folder in File Explorer.
3. Double-click `Update_ERP_Matcher.bat` and confirm successful completion.
4. Launch again using the same desktop shortcut.

Alternatively, from PowerShell inside the project folder:

```powershell
.\Update_ERP_Matcher.bat /nopause
if ($LASTEXITCODE -ne 0) { throw 'Update failed. Contact NVAI Labs before launching.' }
.\Launch_ERP_Matcher.bat
```

The updater checks repository safety, retrieves approved changes from `main`, and verifies installation readiness. No new clone or manual source replacement is normally required. Do not run Git pull, force reset, or modify dependencies to work around a failed update. The updater follows `main`, not release tags. Only update when instructed by IT.

## 8. Troubleshooting

| Problem | Action |
| --- | --- |
| Python or Git not recognized | Verify installation and PATH; reopen PowerShell. |
| GitHub access denied | Accept the invitation and authenticate with your authorized account. |
| Installation required or incompatible environment | Run the installer as directed by IT; do not manually create readiness markers. |
| PowerShell blocks Activate.ps1 | Do not activate manually. Use the batch launcher. |
| Company policy blocks Python or batch execution | Contact IT; do not bypass security restrictions. |
| Port 8501 occupied | Stop the older ERP Matcher or existing instance. Do not terminate unfamiliar processes. |
| Browser does not open | Open http://127.0.0.1:8501 after confirming the launcher is running. |
| Shortcut points to wrong folder | Ask IT to review the shortcut and recreate it from the correct installed folder. |
| Updater refuses local changes | Contact IT. Do not reset or delete files to bypass protection. |
| Excel export or validation fails | Review the reported issue and configuration; send a sanitized reproduction to IT. |
| Streamlit width deprecation warning | Known V3.0.0 maintenance item; report if functionality is affected. |

For IT diagnostics, run these commands inside the actual project folder:

```powershell
Get-Location
git status
git branch --show-current
git rev-parse HEAD
Test-Path '.venv\erp_matcher.ready'
& '.\.venv\Scripts\python.exe' --version
& '.\.venv\Scripts\python.exe' -m pip check
```

Report the application version, affected module, error text and sanitized screenshots. Never send confidential ERP data through unauthorized support channels.

## 9. Employee installation acceptance checklist

- [ ] Individual GitHub access accepted.
- [ ] Python 3.14.x and Git verified.
- [ ] Production `main` cloned into a separate writable folder.
- [ ] Installer completed successfully; readiness marker and pip check passed.
- [ ] All three modules accessible; synthetic processing and exports verified.
- [ ] Desktop shortcut created and tested with VS Code and PowerShell closed.
- [ ] Employee knows how to stop the application, clear session data and update.
- [ ] Employee understands confidentiality and business approval requirements.

## 10. IT maintenance and release workflow

For NVAI Labs maintainers only: make changes in the development repository (`C:\erp\matcher`, branch `feature/data-comparison`), not employee installations. Start with a clean synchronized development branch; if production has merge commits not present in development, reconcile them through the approved Git workflow before preparing another release.

Update the application version for software changes, add regression coverage, and run manual tests and the full suite using the project virtual environment:

```powershell
& '.\.venv\Scripts\python.exe' -m pip check
& '.\.venv\Scripts\python.exe' -m pytest tests/ -q -W error
git diff --check
```

The initial V3.0.0 baseline is 3,401 passing tests. Review and stage only approved files, commit and push to the development branch, then review a production pull request or use an authorized fast-forward publication. Keep main protected where supported. Since employees can fetch main as soon as it changes, coordinate the publishing window and ask employees to wait for IT approval before updating. Test the actual updater and functionality in the separate production testing installation before announcing the release. Tag the exact accepted production commit with a new version tag; never move an existing stable tag. Documentation-only changes may be published without changing the application version or existing release tag.

If a release fails acceptance, stop the rollout and coordinate a verified corrective release or IT-managed recovery. Never force-push or force-reset employee installations.

## 11. Quick reference

| File | When to use |
| --- | --- |
| `Install_ERP_Matcher.bat` | First installation or IT-directed repair |
| `Launch_ERP_Matcher.bat` | Daily startup (via desktop shortcut) |
| `Update_ERP_Matcher.bat` | When NVAI Labs announces an update |
| `USER_GUIDE.md` | Detailed module usage |
| `TEAM_INSTALLATION_GUIDE.md` | Installation, desktop shortcut and support |

**Support:** NVAI Labs — Nael General Contracting LLC.  
**Stable baseline reference:** `v3.0.0`, commit `56059a3f32f0b637e002df29b1c93f2780358b57` (as confirmed during project handover).
