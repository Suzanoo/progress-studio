# WIN-REL-2 - Windows Installer v2.3.1

## Release

- Date: 2026-11-29
- Status: ACCEPTED
- Source baseline: 29a2bc1e63ecd4061154c4c5051d92511c6200b9
- Source tag: kpi1-schedule-variance-stable
- Previous version: 2.3.0
- Release version: 2.3.1

## Scope

- Include accepted KPI-1 Schedule Variance Time alignment.
- Synchronize application, package and installer versions.
- Preserve existing application logic and packaging infrastructure.
- Preserve AppId, installation path, branding and shortcuts.
- Support upgrade from version 2.3.0.

## Verification

- Focused release tests: PASS
- Portable build and smoke gate: PASS
- Portable isolation probe: PASS
- Inno Setup compilation: PASS
- Native upgrade acceptance: ALL PASS
- Product Owner acceptance: ALL PASS

Native upgrade acceptance includes installed version,
desktop shortcut, application launch, existing sessions,
workbook creation and KPI-1 verification in native Excel.

## Accepted artifact

- Filename: ProgressStudio-Setup-2.3.1.exe
- Size: 26536969 bytes
- SHA256: 48BDABFD1664AEEA00A3A776E1D99E0980E5D33C357F2F670A41BADCF4A55802

## Release boundaries

The existing WIN-REL-1 packaging infrastructure was reused.
No application calculation logic was changed in WIN-REL-2.
Native upgrade acceptance was confirmed by the Product Owner.
A new clean-machine VM acceptance was not performed.
The installer binary remains a release artifact outside Git.
