<p align="center">
  <img src="progress_studio/assets/brand/progress_studio_icon.png" width="96" alt="Progress Studio S-curve icon">
</p>

<h1 align="center">Progress Studio</h1>
<p align="center"><strong>Plan in P6 or MSP. Report progress in Excel.</strong></p>
<p align="center">Construction progress reporting · BOQ mapping · Payment requirements · S-curves</p>

<p align="center">
  <a href="#workflow">Workflow</a> ·
  <a href="#capabilities">Capabilities</a> ·
  <a href="#quick-start">Quick start</a> ·
  <a href="docs/README.md">Documentation</a> ·
  <a href="docs/ROADMAP.md">Project status</a>
</p>

---

**Progress Studio 2.4.0 · Controlled pilot** for Windows x64 and Intel Macs running Monterey 12.7.6. [Installation and verification](docs/CONTROLLED_PILOT.md) · [User workflow](docs/USER_WORKFLOW.md)

Import your construction schedule once. Update progress in Excel, compare plan with actuals, and prepare BOQ payment reports from the same project. Keep the original XML, workbook and project session together.

## Workflow

```mermaid
flowchart LR
    A[Primavera P6 / Microsoft Project XML] --> B[Progress Studio]
    B --> C[Progress workbook]
    B --> D[BOQ mapping and payment preparation]
    C --> E[Weekly / Monthly Excel reports]
    D --> F[BOQ payment projection and export]
```

1. **Create:** import a P6/MSP XML schedule, choose a weighting basis, weekly cutoff, and plan distribution, then generate a Progress workbook.
2. **Update:** enter actual progress in editable Excel cells; use **F9 and Save** to recalculate. Optionally map BOQ amounts, prepare Payment Input, or prepare manual BOQ requirements.
3. **Report:** refresh generated views using **Rebuild**, or export separate BOQ payment reports from the reviewed payment workflow.

> **Important:** Excel recalculation is not the same as a Python Rebuild. Snapshot reports must be refreshed using their owning operation. BOQ payment projections are planning/reporting outputs, **not certified payments**.

## Capabilities

| Area | What it provides |
| --- | --- |
| **Progress & S-curves** | Weekly/monthly Plan and Actual, dashboard, progress views, and a compact weekly presentation. |
| **Weight selection** | Equal, Duration, or selected Amount; Amount is not assumed to be money without appropriate source evidence. |
| **BOQ Mapping** | Allocate BOQ item amounts to schedule activities with saved mapping shares. |
| **Payment Input** | Prepare activity payment requirements and Amount-weighted WBS rollups. |
| **BOQ Payment Projection** | Project mapped activity requirements to BOQ items with explicit coverage and diagnostics. |
| **BOQ Payment Export** | Generate a separate Excel report with Percentage, Amount, Trace, and protected snapshot data. |
| **Manual BOQ Requirements** | Prepare, save, and include manually entered BOQ requirements alongside activity-mapped requirements, with origin separation. |
| **Earned Value** | Live EV reporting using Activity Amount or BOQ Mapping monetary sources. |
| **P6 XML Amount Writeback** | Reviewed export of selected workbook Amounts to a separate P6 XML file; source files are preserved. |
| **ENG / THA desktop UI** | Select interface language; changes take effect on next application launch. Workbook formulas and sheet identities remain unchanged. |

### Payment workflow

**Prepare BOQ Requirements → Edit and Save BOQ Requirement Input in Excel → Export BOQ Payment Workbook**

The exported BOQ payment workbook is a **separate report**. It is not a replacement for the source BOQ or the Payment Input workbook. See [manual requirements](docs/BOQ_MANUAL_REQUIREMENTS.md), [payment projection](docs/BOQ_PAYMENT_PROJECTION.md), and [payment export](docs/BOQ_PAYMENT_EXPORT.md).

## Quick start

Use only the installer supplied for your pilot group. No separate Python installation is needed for the desktop app.

| Platform | Start here |
| --- | --- |
| Windows x64 | Close Progress Studio, run the approved setup, then open Progress Studio from Start. |
| Intel Mac · Monterey 12.7.6 | Open the approved DMG, drag Progress Studio to Applications, eject the disk and open the app from Applications. |

For your first report, open **Create**, choose a P6 or MSP XML file, review the weighting and cutoff, then generate the workbook. Use Excel to recalculate and save edits before generating an adjusted report. See [editable BOQ plans](docs/BOQ_EDITABLE_PLAN.md) and [Original and Adjusted Word reports](docs/BOQ_ADJUSTED_REPORTS.md).

### Developers

**Run from source** (Python 3.10+ with Tkinter):

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e ".[dev]"
python desktop.py
```

For release engineering see [platform packaging](packaging/README.md).

## Documentation

| I want to… | Start here |
| --- | --- |
| Create and update a workbook | [User workflow](docs/USER_WORKFLOW.md) |
| Understand weighting and Earned Value | [Weight selection](docs/WEIGHT_SELECTION.md) · [EV monetary sources](docs/EV_MONETARY_SOURCES.md) |
| Work with BOQ payment reports | [BOQ projection](docs/BOQ_PAYMENT_PROJECTION.md) · [BOQ export](docs/BOQ_PAYMENT_EXPORT.md) · [Manual requirements](docs/BOQ_MANUAL_REQUIREMENTS.md) |
| Write Amounts back to P6 XML | [P6 XML writeback](docs/XML_AMOUNT_WRITEBACK.md) |
| Find project status and open work | [Roadmap](docs/ROADMAP.md) · [Next steps](docs/NEXT_STEPS.md) |
| Develop or verify the application | [Development](docs/DEVELOPMENT.md) · [Testing](docs/TESTING.md) · [Architecture](docs/ARCHITECTURE.md) |

Browse the full [documentation index](docs/README.md) or [Changelog](CHANGELOG.md).

## Project status and boundaries

The Windows and Intel Mac pilots have been accepted separately. REL-3 brings them together for final verification. No public download or Apple Silicon build is offered.

- **XW-DP (two-decimal XML writeback)** is a separately authorized investigation/implementation task; **not claimed as shipped here**.
- Mini Gantt was **cancelled**. Finance code remains available for compatibility but is hidden from normal V1.1 navigation.
- This repository's source milestones do not establish that a new installer or signed public release has been published.

## Development and tests

```powershell
python -m pytest -q
```

See [Engineering workflow](docs/ENGINEER_WORKFLOW.md) and [Release checklist](docs/RELEASE_CHECKLIST.md).
