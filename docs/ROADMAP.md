# Progress Studio — Roadmap and milestone status

[Product overview](../README.md) · [Documentation index](README.md) · [Open investigations](NEXT_STEPS.md)

## 2.4.0 controlled pilot · 9 December 2026

DOC-1 baseline `cd8e05c`. REL-1 Windows x64 and REL-2 Intel Monterey accepted individually. [REL-3](CONTROLLED_PILOT.md) is under final verification. There is no public release.

BWR-1 editable BOQ plans and [BWR-2 adjusted Word reports](BOQ_ADJUSTED_REPORTS.md) are integrated. BWR-2 stable tag `bwr2-adjusted-boq-word-reports-stable` points to `4f4aeb2`.

## Accepted and closed

| Area | Milestone | Accepted evidence / reference |
| --- | --- | --- |
| Product foundation | V1, V1.1 | `progress-studio-v1-stable`, `progress-studio-v1.1-stable` |
| Progress reporting | Weekly Compact V1 and Final Presentation | `weekly-compact-v1-stable`, `weekly-compact-final-presentation-stable` |
| Amount workflow | A1 Amount-First; WU-1 Cutoff Placement; WU-2 Duration Columns | `amount-first-a1-stable`, `wu1-cutoff-placement-stable`, `wu2-duration-columns-stable` |
| BOQ Update | BU-1 Amount-only BOQ Update | `bu1-boq-amount-update-stable` |
| P6 XML | XW-1 Engine and XW-2 Desktop Integration | `xw1-p6-xml-writeback-stable`; XW-2 accepted as the baseline for subsequent PI-1 work |
| Payment Input | PI-1 Activity Amount / WBS Rollup | `pi1-payment-input-rollup-stable` |
| BOQ Payment | BP-1 Projection | `bp1-boq-payment-projection-stable` |
| BOQ Payment | BP-2 Separate Workbook Export | Accepted before BP-3 work; see [BOQ Payment Export](BOQ_PAYMENT_EXPORT.md) |
| BOQ Payment | BP-3.2 Amount Completion | `bp32-amount-completion-stable` |
| BOQ Payment | BP-4 Manual BOQ Requirements | `bp4-manual-boq-requirements-stable`; UI refinement `main @ 15d8568` (PO Native UI PASS) |

The accepted BP-4 workflow is **Prepare BOQ Requirements → BOQ Requirement Input → Save → Export BOQ Payment Workbook**. Activity-mapped and manual known planned requirements are composed in the report with separate origin and coverage evidence. BOQ projections are **not certified payment**.

## Open, deferred, or separately authorized

| Topic | Status / boundary |
| --- | --- |
| **Payment Plan Report** | [Payment Plan Report](PAYMENT_PLAN_REPORT.md) is integrated at `payment-plan-report-v1-stable`. PO-approved deferrals: PR-I01 revision-aware restore, PR-I02 Amount-First compatibility and PR-I03 formula-source compatibility. WF-1 and WF-2 deferred. |
| **XW-DP — XML Decimal Precision** | PO approved two-decimal XML output direction; implementation and regression acceptance **not completed**. Do not claim shipped. |
| **Weekly Compact scrolling performance** | Investigation/proof requested; no accepted production change established in this status record. Preserve accepted visuals and live behavior. |
| **NS-1 — Rebuild weight-basis conversion** | Open investigation question; no automatic conversion authorized. |
| **NS-2 — Actual progress preservation on Rebuild** | Open investigation question; no conflict policy authorized. |
| **XW-3 / BR-0 structural BOQ work** | No production implementation authorization. |
| **DOC-1 — GitHub presentation and documentation** | Accepted and closed by PO; documentation-only, no code/release changes. |

## Explicit exclusions

- **MS-3 Mini Gantt:** cancelled by PO; do not list as an upcoming feature.
- Finance/AI navigation: hidden in the accepted V1.1 desktop product; retained Finance implementation is not advertised as an active UI feature.
- Native P6 import may apply its own precision behavior; acceptance of XW-1/XW-2 does not establish the separately proposed XW-DP two-decimal rule.

## Historical evidence

Historical accepted test counts are retained in [Changelog](../CHANGELOG.md) and feature contracts. They are **not** a claim of a current full-regression run. The [pre-production roadmap](history/PRE_PRODUCTION_ROADMAP.md) is archival and does not authorize old milestones.

## Retained cancellation

MS-3 Planning Overview / Mini Gantt remains cancelled; UX-1 does not revive it.
