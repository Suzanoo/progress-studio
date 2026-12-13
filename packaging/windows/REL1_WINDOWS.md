# REL-1 controlled Windows pilot, version 2.4.0

For [REL-3](../../docs/CONTROLLED_PILOT.md), use the common-source handoff and its offline kit. Earlier preparation instructions below describe individual engineering stages. Retain the existing security policy.

Use a fresh, reviewed source directory and an existing x64 Windows builder with CPython 3.12 x64, Tk, pip, Git (source preparation only) and Inno Setup 6.3 or later in the 6.x line. Use standard-user PowerShell. Keep Windows security policy in effect. This pilot has no signing or publishing step. Excel and Word are needed only on the native acceptance machine. Record their versions and the exact Windows build.

## Prepare

Use the REL-1 handoff's prepare_source.py to export the verified baseline and overlay reviewed files into a new directory. Retain the base SHA, overlay manifest and source-tree SHA list outside the source. Use the handoff's verification command immediately before each build stage. Candidate builds remove disposable build output in this new directory. Keep all customer files elsewhere.

Retain the accepted 2.3.1 setup separately. Check its SHA-256 against WIN_REL_2.md (48BDABFD1664AEEA00A3A776E1D99E0980E5D33C357F2F670A41BADCF4A55802). In a clean disposable Windows profile/VM install that setup into an empty directory. Before launching it or adding user files, copy the entire installation folder for the previous-payload comparison. Use a second disposable profile for fresh-install acceptance. Retain a snapshot and copies of test projects outside both installation directories.

## Portable build and independent check

From the prepared source root, set real paths. The evidence directory must be new and outside the source.

```powershell
$record = 'C:\Pilot\evidence-001'
$py = (Get-Command python.exe).Source
.\scripts\build-windows-candidate.ps1 -Stage Portable -Evidence $record -Python $py -SourceManifest ..\candidate.sha256
```

This runs the CPython/platform check, downloads exact SHA-256-locked wheels, installs them offline into isolated QA and build environments, runs the repository preproduction gate (unit, regression, integration, acceptance, smoke and wheel), then the established portable build and isolated WIN-2 probe. Archive the evidence including wheels, file inventories, resolved versions, environment details, and transcripts. A later rebuild may seed downloads from the archived wheels via pip's PIP_NO_INDEX and PIP_FIND_LINKS environment variables in its build shell. Use the same Python patch, installer tools and reviewed source. Compare every resulting digest; reproducible inputs do not guarantee a byte-identical PE timestamp.

Copy the complete dist/ProgressStudio directory to the clean, standard-user Windows desktop with no developer Python or source tree. Run the WIN2_CHECKLIST.md gate and the handoff fixture workflows there. Record result, portable.csv identity, OS, user scope, and exceptions. Return to the original source and build shell only after it passes.

## Installer compilation and identity

```powershell
.\scripts\build-windows-candidate.ps1 -Stage Installer -Evidence $record -SourceManifest ..\candidate.sha256 `
  -PreviousSetup 'C:\Pilot\Recovery\ProgressStudio-Setup-2.3.1.exe' `
  -PreviousInstall 'C:\Pilot\Recovery\Pristine-2.3.1' `
  -InnoCompiler 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe'
```

The stage compares current payload bytes with the WIN-2 inventory, checks the old installer digest, records its install inventory and compiler identity, invokes build-windows-installer.ps1 (including fresh isolation), checks the portable and setup version resources, and records file size, signature status and SHA-256. Output is dist/installer/ProgressStudio-Setup-2.4.0.exe. Use the candidate wrapper for this milestone so previous-payload evidence is included. The lower-level WIN-1/2/3 scripts remain available for their existing engineering uses.

The compiler builds exact-path cleanup entries from files absent in the new _internal tree. Each entry is checked against the prior file hash at install time. A modified file or reparse point is preserved. No recursive directory deletion is used. Test this behavior on a disposable copy and retain the before/after inventories. For a clean upgrade all original obsolete files must be gone. Investigate unexpected survivors or missing files before progressing. Keep a modified-obsolete-file check separate from that clean case.

## Native validation and recovery

Run the five native gates in the handoff on the exact setup SHA-256. Record shortcut path/target and HKCU Installed Apps DisplayName, DisplayVersion, InstallLocation and UninstallString. Compare every installed payload relative path/hash with portable.csv. Compare the unchanged recovery and test-data hashes after installation, upgrade and removal. The installer adds its own uninstall files. Close the application before replacement, and install into its own per-user directory.

An unsigned controlled-pilot executable may show Unknown publisher or a SmartScreen warning. Compare Get-FileHash -Algorithm SHA256 with artifacts.csv obtained through the approved internal handoff. Hash matching checks file identity, not publisher trust. If machine policy blocks installation, stop and report it. Record Windows signature status from Get-AuthenticodeSignature; do not infer signing from the icon or setup filename.

On failure retain logs and isolate the specific candidate checksum. Restore the disposable VM snapshot, or close and uninstall the candidate, reinstall the verified 2.3.1 recovery setup and reopen a backup copy of the 2.3.1 test session. Keep original project files, settings and backups outside the install directory. Do not assume 2.3.1 can read newly created 2.4.0 artifacts. No public distribution is authorized. For REL-3, rebuild Windows against the final shared reviewed commit if macOS work changes the source.
