# Changelog

## 2.4.0 controlled pilot candidate · 2026-12-09

- Windows x64 per-user setup and Intel Monterey application bundle share the same desktop source. Windows keeps Control shortcuts. macOS uses Command and passes file paths literally to Finder.
- Includes editable BOQ plans and Original or Adjusted Word reports. The release integration changes no calculation or session format.
- Separate platform acceptances recorded. See [pilot status](docs/CONTROLLED_PILOT.md) for the remaining common-source gates.

## Documentation and recent accepted milestones — 2026-11-09

- **DOC-1 (documentation refresh):** reorganized product README, documentation index and roadmap. No application behavior, version number, or public distribution changed.
- **BP-4 — Manual BOQ Requirements:** accepted Prepare → BOQ Requirement Input → Save → Export workflow; combined mapped and manual planned requirements with separate provenance/coverage. Stable tag `bp4-manual-boq-requirements-stable`.
- **BP-4 UI refinement:** accepted Payment page order, compact export dialog, vertical scrolling and mouse wheel. Committed as `15d8568` after PO Native UI PASS.
- **BP-3.2:** Amount Completion accepted; stable tag `bp32-amount-completion-stable`.
- **BP-2:** separate BOQ Payment Workbook Export accepted; Percentage, Amount, Trace and protected `_BP_Data` reporting contract.
- **BP-1 / PI-1:** BOQ payment projection and Payment Input WBS rollup accepted; tags `bp1-boq-payment-projection-stable`, `pi1-payment-input-rollup-stable`.
- **BU-1 / XW-1 / XW-2:** Amount-only BOQ Update and P6 XML Amount Writeback workflow accepted. Two-decimal XML writeback (**XW-DP**) is separate, not yet shipped.

> This summary records accepted source milestones, not a new signed installer, version bump, or current regression run. Earlier changelog entries are retained below unchanged.

## Weekly Compact Final Presentation — accepted, 17cc3f3

- Weekly physical timeline with Monthly Gantt body and monthly bottom data
  sourced from `main_monthly`; full Weekly S-Curve retained.
- Monthly checkpoint markers/labels and distinct purple current-cutoff markers.
- Shared editable Weekly cutoff on `main`; Compact linked cutoff is read-only.
- Windows regression: 839 passed, 6 skipped, 6 subtests passed, 0 failed.
- Desktop Excel acceptance passed after F9, edit/F9, cutoff/collision, outline,
  and Save/Close/Reopen. Tag: `weekly-compact-final-presentation-stable`.

## Weekly Compact V1 — accepted, c9087ea

- Weekly-as-Monthly compact chart-first presentation using shared Weekly cutoff.
- Tag: `weekly-compact-v1-stable`.

## V1.1 product experience — accepted, b16ddb0

- Modern/simple ttk Home and Help, charcoal/gold theme and canonical S-curve icon.
- Target-first Rebuild retaining Progress/Payment Snapshot/Live and live EV sources.
- Central ENG/THA presentation resources; preference applies next application launch.
- Finance/AI hidden from normal navigation; underlying engines retained.
- Workbook README explains existing `okmd` edit protection (not encryption).
- Product-first README and relocated active engineering docs/history with updated links.
- Product Owner accepted the V1.1 milestone; tag: `progress-studio-v1.1-stable`.
- No new installer/customer release is claimed by this source changelog.

## V1 accepted stable — d0db778

- MS-1 Equal/Duration, MS-2 XML Amount and Monthly % Complete correction accepted.
- EV Activity Amount / BOQ Mapping sources and milestone earning accepted.
- MS-3 Planning Overview / Mini Gantt CANCELLED; MS-4 Full Regression Closure completed.
- Accepted regression: 797 passed, 6 skipped, 6 subtests passed, 0 failed.
- Tag: `progress-studio-v1-stable`.

## Historical — Repository documentation reset

- Replaced the milestone-heavy root README with a product flow / input / output front door.
- Rewrote `ARCHITECTURE.md` as the current ownership/flow source of truth.
- Replaced `README_ROADMAP.md` with the pre-production `ROADMAP.md`.
- Archived milestone, acceptance, freeze and v2.3 user-guide documents under `docs/history/`.
- Added current `docs/USER_WORKFLOW.md` and `docs/DEVELOPMENT.md`.
- Removed obsolete numbered-script instructions from `example/run_examples.txt`; `example/README.md` now points to current entry points.

## LW-13.2.1 — Monthly Cutoff Label Fix

- Monthly red-line label now displays `Cutoff Month YYYY` by formatting the existing monthly category source cells as `mmmm yyyy`.
- Weekly cutoff label behavior is unchanged.
- No chart source columns, formulas, geometry, or data-flow architecture changed.

## LW-12.4 — Independent Cutoff Renderers

- Replaced Dashboard-follow/override cutoff behavior with three independent cutoff states: Dashboard, `main`, and `main_monthly`.
- `main` Weekly Actual and cutoff line now read only the local Weekly cutoff selector.
- `main_monthly` Monthly Actual and cutoff line now read only the local Monthly cutoff selector.
- Kept Dashboard `K5` fully independent; changing any one view no longer mutates the other two cutoff values.
- Added a red dashed cutoff line to both traditional overlays using a chart error-bar series, with a `Cutoff <date>` label at the top.
- Preserved all-marker Plan/Actual curves, tinted value labels, transparent Chart/Plot areas, project-bounded horizontal span, and outline-responsive two-cell geometry.

## LW-12.3.3 — Project-Bounded Overlay + Local Cutoff

- Raised the responsive overlay bottom anchor to the boundary immediately above the S-Curve Plan helper row.
- Restricted Weekly and Monthly overlay series to reporting periods that cover Project Start through Project Finish instead of plotting margin periods before/after the project.
- Added compact Cutoff Date selectors to `main` and `main_monthly` in the Activity Data spacer row outside the chart footprint.
- Each local cutoff follows Dashboard cutoff initially; choosing a local date overrides only that sheet overlay, while clearing the cell falls back to Dashboard cutoff.
- Preserved all-marker size 7, all value labels, tinted label backgrounds, transparent Chart/Plot areas, 0–100% Y scale, and outline-responsive two-cell geometry.

## LW-12.3.2 — Overlay Label Readability

- Kept value labels on every Weekly and Monthly Plan/Actual marker.
- Styled Plan labels as compact pale-blue tags above the curve with dark-blue text.
- Styled Actual labels as compact pale-green tags below the curve with dark-green text.
- Reduced overlay label text to 7 pt and added thin series-tinted borders so values remain readable over schedule bars.
- Preserved responsive two-cell geometry, all-marker size 7, transparent Chart/Plot areas, cutoff behavior, and 0–100% Y scale unchanged.

## LW-11.3.6 — Marker-Only Cutoff

## LW-12.1 / LW-12.2 — Traditional Curve Overlay Prototype

- Added Weekly S-Curve overlay on `main` and Monthly S-Curve overlay on `main_monthly`.
- Reused `Dashboard_Data` Plan/Actual sources with the existing Dashboard cutoff contract.
- Enabled circle markers on every Plan and Actual point; no data labels or axis titles.
- Added transparent chart area and fixed prototype geometry anchored at the first timescale column.
- Overlay Actual series follows Dashboard cutoff without adding a second S-Curve calculation engine.


- Removed all data labels from the Plan/Actual cutoff marker series.
- Kept one marker point per series at the selected cutoff date.
- Kept marker helper series hidden from the legend; KPI cards remain the sole numeric summary.
- Preserved the LW-11.3.5 calculation, KPI, icon, and F9/Save contracts unchanged.

## LW-11.3.4 — KPI Gap and Marker Label Polish

- Restored signed schedule variance in KPI Card 3 as a second line beneath status (`+x.xx%`, `-x.xx%`, or `0.00%`).
- Positioned the Plan cutoff label above its marker and Actual below its marker.
- Removed marker-only helper series from the chart legend so only Plan and Actual remain.
- Suppressed the Actual cutoff marker when it exactly overlaps Plan, preventing duplicate labels at 0% or any coincident value.
- Preserved the LW-11.3.2/11.3.3 Actual cutoff contract and KPI source logic unchanged.

## LW-11.1–11.3 — Progress Curve Contract

- Restored `progress` as the Live Workbook S-Curve calculation contract.
- Moved Actual cutoff ownership out of `main` and into `progress`.
- Kept Plan as the full baseline from project start through project finish.
- Changed Monthly Dashboard curves to use the last `progress` point in each month instead of re-deriving from `main_monthly`.
- Reduced `Dashboard_Data` to Weekly/Monthly selection only; it no longer applies a second cutoff rule.
- Preserved Manual calculation with calculate-on-save so F9/Save refreshes the live curve chain.

## MS-P1.19 — Snapshot Progress Table

- Changed `progress_table` from a large live weekly dependency matrix to a value-only Plan/Actual snapshot.
- `main` remains the editable weekly master for Amount, Plan, and Actual inputs.
- Project/WBS rows in the snapshot are recalculated from current Activity values at export/rebuild time.
- Mapped/Rebuild export now refreshes `progress` and `progress_table` from the final `main` before building the Dashboard.
- Dashboard Activity Progress continues to respond to Cutoff Date by summing snapshot values, but user edits in `main` enter the activity snapshot only on the next Export/Rebuild.
- Preserved the historical `checked_links` metadata count for compatibility while validating that snapshot cells contain no formulas.

## MS-R1 — Self-contained Rebuild Workbook

- Upgraded `.progressstudio` project schema from v7 to v8.
- Saved projects now embed verified Progress and BOQ workbook snapshots.
- A v8 project can restore its sources from a local integrity-checked cache when the original files are missing, renamed, or on another machine.
- Export workspace now presents **Rebuild Latest Workbook**, reusing the current generation/export engine and saved mapping/tree state.
- Legacy v7 and older projects migrate safely but require one successful source relink/open and Save before standalone rebuild is available.
- Actual Progress migration from an edited legacy workbook remains explicitly out of scope for MS-R1.

## MS-P1.8 — Dashboard Data and Theme Refactor


## MS-P1.14 — Progress-Source Dashboard

- Dashboard KPI Plan/Actual now read the stable `progress` sheet directly at the selected cutoff.
- Time Impact = rounded baseline project duration (`project_finish - project_start`) × absolute schedule variance.
- Schedule Status and Time Impact cards use delay/ahead/on-schedule conditional colors.
- `Dashboard_Data` remains a thin Weekly/Monthly chart adapter instead of duplicating schedule business logic.
- Activity Progress now mirrors the main-sheet native Excel outline hierarchy for Project → WBS → Activity drill-down.

## MS-P1.13 — Dashboard + Main Filter Polish

- Dashboard Activity Progress now renders every progress row instead of stopping at eight.
- Removed the Status column; the exception table now exposes only the WBS filter.
- Main worksheet keeps a full AutoFilter range but shows filter buttons only on Row Type and P/A.

- Fixed blank `Dashboard_Data` when `progress.week_start` contains worksheet-reference formulas.
- Added dynamic progress-header discovery and date parsing.
- Added a clear generation error when weekly dashboard data cannot be built.
- Cleaned up Dashboard controls and initialized the cutoff date with a real value.
- Added editable Dashboard theme config at `progress_studio/config/dashboard_theme.json`.
- Dashboard remains generated before BOQ mapping.

# Changelog

## MS-P1.6 — Excel Dashboard

- Added a separate `Dashboard` worksheet as the first workbook tab.
- Added Weekly / Monthly and Cutoff Date dropdown controls.
- Added formula-linked KPIs, S-Curve, and Activity Progress summary.
- Added hidden `Dashboard_Data` helper sheet while preserving `main`, `progress`, and `progress_table`.
- Integrated dashboard generation into both fresh workbook generation and mapped workbook export.
- Added automated dashboard and generation-progress tests.

## MS-P1.2 — Cached Workbook Identity

- Cache Progress and BOQ workbook identities at load/relink boundaries.
- Autosave now writes only the project JSON and no longer reopens or hashes Excel workbooks on every mapping action.
- Manual Save and Save As reuse the verified in-memory identities.
- Preserve safe relink and workbook mismatch protection from MS-P1.1.
- Add regression coverage proving cached session creation performs no workbook fingerprinting.

## MS-P1.1 — Workbook Identity & Safe Relink

- Replaced binary-only workbook matching for new projects with a stable Excel semantic identity.
- Allowed moved, renamed, re-saved, and formatting-only workbook changes to relink safely.
- Continued rejecting worksheet data or formula changes that may invalidate mappings.
- Preserved strict SHA-256 validation for legacy project sessions until they are saved again.
- Upgraded the mapping session schema from version 6 to version 7 with automatic migration.
- Updated relink guidance and added regression tests for Excel re-save, formatting, rename, mismatch, and legacy sessions.

## MS9.1 — Production desktop UI foundation

- Rebuilt the desktop shell around the approved production mockup: menu bar, navigation sidebar, six-stage workflow header, mapping-first workspace, and application status bar.
- Preserved the existing mapping, session, allocation, export, and workbook-generation behavior.
- Centralized the visual design system in `presentation/gui/theme.py`.
- Centralized new English-first interface text in `presentation/gui/strings.py` for future localization.
- Fixed release-version drift between desktop settings and `progress_studio.version`.
- Added MS9.1 architecture tests and a headless desktop launch smoke test.

## MS-6.1 — Excel export compatibility hotfix

- Fixed Excel repair warning caused by duplicate worksheet and Table AutoFilters.
- Added direct OOXML table and relationship validation before atomic export replacement.
- Added empty-allocation and Excel compatibility regression tests.
- Consolidated milestone and acceptance documentation under `docs/`.
- Removed obsolete phase acceptance notes and premature MS-7/MS-8 acceptance files.

# Release Notes

## V3 MS-6 — Final Workbook Export

- Added validated, atomic mapped-workbook export.
- Added Mapping Summary reconciliation worksheet.
- Added partial-export confirmation and final status reporting.
- Preserved formulas and existing workbook sheets.
- Added formatted BOQ Activity Mapping table with Mapping ID and stable BOQ ID.
- Prevented accidental source-workbook overwrite.
- Added full MS-6 export tests.

# MS-5 Session Hardening

- Added session schema version 2 and v1-to-v2 migration.
- Stored workbook filename alongside saved absolute path and SHA-256.
- Added safe relink flow for moved or renamed workbooks.
- Rejected relink candidates whose content differs from the saved fingerprint.
- Added clearer validation messages and migration/relink tests.
- Documented that Undo history starts fresh after a session is loaded.

# Release Notes

## 2.0.4

- Add an embedded desktop S-curve preview sourced from the generated progress workbook.
- Refresh the chart after every successful run so distribution and cutoff changes are visible immediately.
- Keep chart rendering isolated from workbook generation; a chart error does not invalidate output.

## 2.0.1

- Removed obsolete root-level `excel_toolkit/`.
- Moved Activity ID rules into the domain layer.
- Moved distribution algorithms and auto-selection rules into the services layer.
- Moved Excel theme helpers into Excel infrastructure.
- Preserved the approved end-to-end regression manifest.

# Progress Studio 2.0.0

## Release status

Progress Studio V2 is the completed architectural refactor of V1.

## Completed changes

- Replaced procedural scripts `01` through `07` with seven in-process pipeline steps.
- Added application, domain, service, infrastructure, pipeline, presentation, and configuration layers.
- Renamed the primary imported schedule worksheet to `main`.
- Removed subprocess-based stage execution and legacy adapters.
- Centralized settings and workbook schema.
- Kept domain models independent from `openpyxl`.
- Added automated architecture, CLI, error-handling, and end-to-end regression tests.
- Updated all user-facing application text and release documentation to English.

## Approved example regression manifest

- WBS nodes: 82
- Activities: 172
- Weekly columns: 76
- OKD data rows: 510
- OKD formula links checked: 40,290
- Final worksheet row counts:
  - `main`: 519
  - `Distribution Report`: 179
  - `progress`: 77
  - `progress_table`: 511 including the header

## Compatibility note

The workbook contains live Excel formulas. Open and save the generated workbook in Microsoft Excel before uploading it to OKD.

## 2.0.3

- Generate sequential child WBS codes for Activity rows in `main`.
- Reuse the same `ActivityWbsSequencer` rule used by `progress_table`.
- Example: parent `1.2` produces `1.2.1`, `1.2.2`, and so on.
- Preserve date formatting for `progress_table` weekly headers.

## 2.0.2

- Fixed missing WBS values on Activity rows in the `main` worksheet.
- Fixed `progress_table` weekly headers displaying Excel serial numbers instead of dates.
- Added regression tests for both fixes.

## V3 MS-2

- Added cascading WBS-2/WBS-3 BOQ filters.
- Kept paginated, memory-backed mapping tables.
- Added golden Progress and BOQ workbooks for regression testing.

## V3 MS-3

- Added the full-allocation BOQ-to-Activity mapping engine.
- Added BOQ allocated amount, remaining amount, mapping status, and mapped Activity display.
- Added exact single-command undo and unmap behavior.
- Updated only affected visible rows after mapping commands.
- Removed the unsafe Clear All action pending session recovery support.

## V3 MS-4

- Added percentage-based BOQ allocation across multiple Activities.
- Added over-allocation validation so combined BOQ shares cannot exceed 100%.
- Added live Partial/Full status and remaining BOQ amount calculations.
- Added pair-specific unmap and exact share undo.
- Added Share % and Allocated Amount columns to mapping export.

### MS-4 UI refinement
- Changed the BOQ table `Remaining` display from money to remaining allocation percentage.
- Kept `Amount` and `Allocated` as monetary values.
- Added store-level percentage calculation and tests.

## V3 MS-5 — Persistent Mapping Session

### Added

- Atomic JSON mapping-session persistence.
- Save Session, Load Session, and Recent Sessions desktop actions.
- Auto-save after mapping changes once a session has been saved.
- SHA-256 validation of Progress and BOQ workbooks during restore.
- Allocation restoration validation.
- Confirmed Clear All command with one-step Undo recovery.
- `README_ROADMAP.md` and `COPILOT.md` for future developers and coding agents.

## [2.3.1] - 2026-11-29

### Fixed

- Align Dashboard SV(t) with the accepted OKD PV-1 calculation.
- Preserve signed schedule variance and cutoff-date assessment.

### Release

- Update Windows installer to version 2.3.1.
- Preserve existing installation and desktop shortcut behavior.
- Native upgrade and Excel acceptance passed.
- See packaging/windows/WIN_REL_2.md for release evidence.

## [2.1.3] - 2026-07-29

### Fixed

- Validate the required `main` worksheet and generated headers when loading Progress workbooks.
- Update mapped Activity Amount values in `main` instead of treating `Amount Mapping` as the export source of truth.
- Rebuild WBS and Project Summary Amount formulas in `main` and keep Actual-row Amount blank.
- Reject exports whose Activity Amount total does not reconcile with the allocated BOQ amount.
- Keep the Activity and BOQ table vertical scrollbars visible during resize.

### Changed

- Deferred S-Curve work outside the current V3 roadmap.
- Replaced the former MS-7 S-Curve milestone with Mapping Workspace UX.
- Added a user-manual TODO describing the Progress workbook contract.

## [2.2.0] - 2026-07-29

### Added

- Added a Focus Mapping workspace mode that collapses the Primavera generator panel.
- Added collapsible Workbook Inputs with automatic collapse after loading.
- Added optional persisted layout preferences for collapsed states and the mapping divider.
- Added `ARCHITECTURE.md` and MS-7 milestone/acceptance documentation.

### Changed

- Start the desktop window maximized with a platform-safe fallback.
- Compact mapping controls and allocate more table width to descriptions.

### Performance

- Added no hover tracking, row tooltips, animation, charts, or continuous repaint loops.

## [2.1.4] - 2026-07-29

### Fixed

- Force Microsoft Excel to rebuild formulas after mapped Activity Amount values are written to `main`.
- Reset the calculation engine ID and remove reliance on stale formula caches.
- Add OOXML regression checks for calculation properties and calculation-chain removal.

### Removed

- Remove the embedded S-Curve preview and its unused desktop service from the current V3 scope.

### Documented

- Clarify that Activity weekly percentages are manual distribution inputs, while WBS and Project Summary percentages are amount-weighted formulas.

## [2.3.0] - 2026-07-29

### Added

- Source-independent Schedule XML reader with namespace-safe field resolution.
- Strict Activity Name, Plan Start, and Plan Finish import contract.
- Aggregated validation errors that stop processing before workbook creation.
- Deterministic generated Activity IDs when source IDs are unavailable.
- Generic, namespace, Unicode, missing-field, malformed XML, and regression fixtures.

### Changed

- Renamed the desktop input from Primavera XML to Schedule XML.
- Kept the former `PrimaveraXmlReader` as a compatibility adapter.
- Isolated XML parsing and validation from the existing workbook, mapping, session, and export pipeline.

## MS-P1.3 Combined Theme Refactor

- Restored WBS level color hierarchy in the main-sheet timescale from the original MS-P1.3 build.
- Kept the separate WBS level hierarchy in the Activity Data section.
- Removed the dark top border from WBS level 1 Activity Data rows.
- Centralized export color configuration in `progress_studio/infrastructure/excel/export_theme.py`.

## MS-P1.5 - Actual Amount formulas

- Calculate Activity Actual Amount from Plan Amount and Actual `% Complete`.
- Roll up Actual Amount to WBS and Project Summary rows.
- Keep weekly Actual progress weighted by full Plan Amount.
- Show Actual Amount cells with the normal currency format instead of hiding them.

## MS-P1.10 - Embedded Dashboard KPI Icons

- Add four lightweight transparent PNG icons for Planned Progress, Actual Progress, Schedule Status, and Time Impact.
- Embed KPI icons inside the generated XLSX so they remain visible on other computers without extra fonts or internet access.
- Add dashboard icon settings to `progress_studio/config/dashboard_theme.json` for enable/disable, size, and asset filenames.
- Add regression coverage that verifies all four icons survive workbook save/reopen.

## MS-P1.18 - Workbook Performance

### Changed

- Use Excel automatic dependency calculation instead of forcing a full workbook recalculation on every open.
- Keep `fullCalcOnLoad` and `forceFullCalc` disabled for normal generation/export while retaining an explicit full-rebuild escape hatch for repair/debug workflows.
- Store generated Activity Plan weekly values as static values in `progress_table`; Actual rows, Amount links, and WBS/Project rollups remain live.
- Store generated Activity Plan monthly values as static values in `main_monthly`; Actual and summary rows remain formula-driven.
- Preserve a non-zero Excel calculation engine ID and request normal recalculation on save.

## MS-R2 - Rebuild from Edited Workbook
- Added an Export workspace action to rebuild the latest workbook while migrating user edits from an existing exported workbook.
- Migration reads only `main` Activity inputs: Amount plus weekly Plan and Actual values.
- Matching uses Activity ID first, then a conservative Description + Plan Start + Plan Finish fallback.
- Weekly values are aligned by reporting date, not by worksheet column position.
- Rebuild regenerates progress, value-only progress_table snapshot, main_monthly, and Dashboard from the migrated main sheet.
- The `.progressstudio` project/mapping state is not modified by this workflow.


## MS-PAY3 to MS-PAY5 - Sparse Requirements + Position Engine
- Replaced Payment Input validation reads with a package-level sparse XML reader.
- Blank requirement cells are skipped entirely; explicit `0%` remains a real requirement.
- Added a one-pass Activity Progress Index from current `main` Plan rows and weekly incremental distributions.
- Added cell-boundary position resolution: 0% -> left edge of first Plan bucket; 0-100% -> right edge of first bucket whose cumulative Plan reaches the requirement; 100% -> right edge of final Plan bucket.
- Payment upload now prepares render positions without drawing lines and reports populated requirements, resolved positions and issues.
- Real NKC2 check: 15 periods / 200 activities / 8 populated requirements resolved 8/8 in about 0.12 s.

## MS-PAY1 - Payment Workspace + Main Snapshot
- Added a dedicated Payment workspace in the desktop sidebar and Tools menu.
- Added one-workbook upload/browse flow with fast Progress Studio `main` validation.
- Added lightweight package-level `main` -> `Payment` snapshot generation.
- Payment output uses Save As and replaces only an existing `Payment` sheet when present.
- No payment lines, matrix, KPI, or payment tables are rendered in this milestone.

## LW-0 — Rebuild / Export UX Contract

- Removed the standalone Export workspace from desktop navigation.
- Moved initial mapped-workbook export into the Create Progress / Mapping flow.
- Split Rebuild UI into Output Mode (Snapshot / Live) and Rebuild Scope (Progress / Payment).
- Kept Snapshot rebuild behavior unchanged.
- Added an explicit guard so Live mode cannot call the Snapshot engine before the Live engine exists.
- Added LW-0 regression tests and froze obsolete pre-LW UI contracts without deleting them.

## LW-11.4 — Dashboard Information + WBS Rollup
- Added Project Start, Project Finish, and Project Value to Dashboard Project Information while preserving View at G5 and Cutoff Date at K5.
- Added chart axis titles: Date and Progress (%).
- Activity Table parent WBS/Project rows now roll up Total from descendant Plan activities and calculate Plan/Actual Amount from that total.
- Total is shown on both Plan and Actual rows for clearer two-row comparison.

### LW-12.4.2 — Cutoff control cleanup + readable label
- Removed legacy duplicate local cutoff controls/validations when rebuilding older workbooks; only the column M selector remains.
- Deduplicated the current column M data validation when overlays are rebuilt repeatedly.
- Increased the red cutoff chart label to bold 10 pt for readability on both weekly and monthly overlays.

### LW-12.4.1 — Traditional overlay cutoff polish
- Fixed Weekly cutoff red line to use the last reporting point at or before the local cutoff.
- Moved local cutoff inputs for `main` and `main_monthly` to column M.
- Kept sheets protected while unlocking only the local cutoff input cells.
- Monthly cutoff displays Month + Year (`mmm yyyy`).
- Added a pale background/border to red cutoff labels and removed overlay legends.

## LW-13 — Dashboard V1 Freeze

- Added the immutable `dashboard-v1-stable` behavior contract.
- Added a dedicated Dashboard regression gate in `tests/test_lw13_dashboard_freeze.py`.
- Documented the frozen Dashboard/Weekly/Monthly cutoff and curve behavior in
  `docs/DASHBOARD_V1_FREEZE.md`.
- No user-visible Dashboard logic was changed from the accepted LW-12.4.2 baseline.

## LW-13.1.1 - Overlay rollback hotfix

- Rolled the traditional overlay renderer back to the frozen LW-13 data flow.
- Removed the LW-13.1 synthetic helper-series architecture; charts again read the existing Dashboard_Data series directly.
- Kept the monthly cutoff-label polish as a display-only change: Monthly uses `mmmm yyyy`; Weekly keeps `dd/mm/yyyy`.
- No new helper columns, formulas, source-of-truth changes, calculation-mode changes, or dashboard data-flow changes.
