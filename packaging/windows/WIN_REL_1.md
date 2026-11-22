# WIN-REL-1 Windows build and acceptance

## Source and prerequisites

Coordinator uses an isolated copy of Suzanoo/progress-studio at 58456d7cb45a596c8ba99560ccb0fdd9f902960f. Resolve ux2-workspace-refinement-stable to a commit and compare both IDs below. Apply the complete files from the reviewed WIN-REL-1 ZIP at that root and match their SHA-256 values to the separate engineering inventory. Use a new working directory for each candidate. The previous accepted installer also displays version 2.3.0. Keep candidates in separate directories identified by source and installer hash.

Use x64 Windows, standard-user PowerShell, x64 Python 3.12 with Tk and pip, and Inno Setup 6 with x64compatible support (6.3 or later). Install the build dependencies from an approved index. Excel is needed on the acceptance machine. Use a writable path with enough free space for the environment, payload and isolated copy.

## Native engineering gates

Run this entire block from the prepared source root. On failure, stop, retain the transcript and repair the cause before starting again. Using a new evidence directory prevents accidental reuse of earlier hashes.

```powershell
$ErrorActionPreference = 'Stop'
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
$base = '58456d7cb45a596c8ba99560ccb0fdd9f902960f'
if ((git rev-parse HEAD) -ne $base -or (git rev-parse 'ux2-workspace-refinement-stable^{commit}') -ne $base) { throw 'Unexpected source baseline' }
$record = New-Item -ItemType Directory -Path (Join-Path $env:TEMP ("WIN-REL-1-" + [guid]::NewGuid()))
Start-Transcript -Path (Join-Path $record.FullName 'build.txt')
try {
    git status --short
    $qaDir = Join-Path $record.FullName 'qa'
    python -m venv $qaDir
    if ($LASTEXITCODE) { throw 'QA environment creation failed' }
    $qa = Join-Path $qaDir 'Scripts\python.exe'
    & $qa -m pip install -e '.[dev,build]' wheel
    if ($LASTEXITCODE) { throw 'Dependency install failed' }
    & $qa scripts/check-preproduction.py
    if ($LASTEXITCODE) { throw 'Release or wheel gate failed' }
    & .\scripts\build-windows-portable.ps1 -Python $qa -KeepBuildVenv
    if (-not $? -or $LASTEXITCODE) { throw 'WIN-1 failed' }
    & .\.build-venv\Scripts\python.exe -m pip freeze --all | Set-Content (Join-Path $record.FullName 'build-dependencies.txt')
    if ($LASTEXITCODE) { throw 'Dependency record failed' }
    & .\scripts\validate-windows-portable.ps1 -WorkRoot $record.FullName
} finally { Stop-Transcript }
```

Engineering runs the resulting complete dist\ProgressStudio folder on a disposable Windows user/VM without Python or the development tree. Complete Gate B in WIN2_CHECKLIST.md, including MSP/P6 Create, Mapping, Payment, Rebuild and the Excel checks where available. Use tests/fixtures/xml/msp_n8.xml and tests/fixtures/xml/p6_n8.xml for repeatable smoke inputs. The repository example/example.xml uses the /project/2007 namespace, which this baseline rejects on Desktop Create. Record results before wrapping that payload. Return to the same build shell and source folder. Then run:

```powershell
Start-Transcript -Path (Join-Path $record.FullName 'installer.txt')
try {
    & .\scripts\build-windows-installer.ps1
    if (-not $? -or $LASTEXITCODE) { throw 'WIN-3 failed' }
    $setup = Get-Item 'dist\installer\ProgressStudio-Setup-2.3.0.exe'
    $app = Get-Item 'dist\ProgressStudio\ProgressStudio.exe'
    Get-FileHash -Algorithm SHA256 -LiteralPath $app.FullName,$setup.FullName |
        Export-Csv (Join-Path $record.FullName 'sha256.csv') -NoTypeInformation
    Copy-Item -LiteralPath $setup.FullName -Destination $record.FullName
} finally { Stop-Transcript }
```

For a nonstandard compiler path, pass -InnoCompiler 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe'. Record Windows build, Python patch, Inno compiler version, package ZIP hash and final installer byte count with the transcript. Dependency ranges can resolve differently over time. For a repeat build use an approved wheel cache and the recorded dependency versions. Compare the candidate hash after every transfer.

Engineering verifies on a disposable standard-user Windows VM: install the exact recorded setup, compare SHA-256 for every portable file against its installed relative path, check Installed Apps and shortcut targets, launch the installed executable, run its --win1-smoke probe and compare its SHA-256 with the portable executable. Check optional desktop shortcut, uninstall and same-build reinstall. Confirm an external sample XML/workbook/session survives uninstall. Retain Windows/installer logs and results. Use a fresh profile or VM snapshot so an older 2.3.0 installation cannot mask the result.

## Product Owner native acceptance

1. From the installed Start Menu entry, confirm the accepted UX-2 layout at your normal Windows scaling. Open Create, Mapping, Payment, Rebuild, Settings and Help. Switch ENG/THA, relaunch and verify Thai text, keyboard focus and layout.
2. Use a copy of a representative project. Open the native file dialog, create a workbook and open it in desktop Excel. Check for repair prompts, inspect Weekly/Monthly/Dashboard, press F9, save, close and reopen. Confirm charts and values match the expected workbook.
3. Record the installer SHA-256, Windows/Excel versions and accept or identify the failed screen/workbook step. Release approval applies to that exact installer.
