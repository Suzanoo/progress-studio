# Progress Studio — Documentation

[← Product overview](../README.md) · [Project status](ROADMAP.md) · [Changelog](../CHANGELOG.md)

This index separates **using the application**, **understanding features**, and **engineering contracts**. Accepted contracts remain authoritative; the landing page is an overview, not a replacement specification.

## Start here — users and planning teams

| Topic | Document |
| --- | --- |
| Create, update, and rebuild workbooks | [User workflow](USER_WORKFLOW.md) |
| UX-1 desktop controls and source safety | [UX-1 desktop experience](UX1_DESKTOP_EXPERIENCE.md) |
| Desktop navigation and ENG/THA | [V1.1 product experience](V1_1_PRODUCT_EXPERIENCE.md) |
| Weekly/Monthly and compact presentation | [Weekly Compact](WEEKLY_COMPACT.md) |

## Features and reporting contracts

| Topic | Document |
| --- | --- |
| Equal / Duration / Amount | [Weight selection](WEIGHT_SELECTION.md) |
| Earned Value sources and Live behavior | [EV monetary sources](EV_MONETARY_SOURCES.md) · [EV Live](EV_LIVE_CONTRACT.md) |
| Schedule variance in calendar days at the selected cutoff | [Dashboard SV(t)](KPI1_SCHEDULE_VARIANCE.md) |
| BOQ Mapping revision and update | [BOQ Update and XML Writeback plan](BOQ_UPDATE_XML_WRITEBACK_PLAN.md) |
| Payment requirements and breakdown | [Payment Input](PAYMENT_INPUT.md) · [Payment Breakdown](PAYMENT_BREAKDOWN.md) |
| Activity and WBS payment plan reports | [Payment Plan Report](PAYMENT_PLAN_REPORT.md) |
| BOQ projection, Excel export and Word reports | [BOQ Payment Projection](BOQ_PAYMENT_PROJECTION.md) · [BOQ Payment Export](BOQ_PAYMENT_EXPORT.md) |
| Manual BOQ payment requirements (BP-4) | [BOQ Manual Requirements](BOQ_MANUAL_REQUIREMENTS.md) |
| Editable BOQ plan and original/adjusted Word report selection | [Editable BOQ payment plan](BOQ_EDITABLE_PLAN.md) · [Adjusted BOQ Word reports](BOQ_ADJUSTED_REPORTS.md) |
| Reviewed P6 Amount writeback | [P6 XML Amount Writeback](XML_AMOUNT_WRITEBACK.md) |

**Payment reports are projections and planned requirements, not certified payments.** XML writeback is a reviewed, separate-file export; it preserves the original P6 XML and Excel inputs.

## Engineering

- [Architecture](ARCHITECTURE.md) describes component and workbook ownership.
- [Development](DEVELOPMENT.md) covers engineering practices. [Testing](TESTING.md) explains the test profiles.

## Collaboration process

- [Coordinator Contract](COORDINATOR_CONTRACT.md) defines translation, review and Git responsibilities.
- [Engineer Contract](ENGINEER_CONTRACT.md) defines scope and evidence requirements. [Engineer Workflow](ENGINEER_WORKFLOW.md) describes investigation, implementation and handoff.

## Project status

- [Roadmap](ROADMAP.md) records milestone status. [Next steps](NEXT_STEPS.md) lists deferred questions. Neither grants blanket implementation authorization.
- [Changelog](../CHANGELOG.md) records release and milestone history.

## Retained Finance references

Finance remains hidden from normal V1.1 navigation. These engineering references make no new user-facing release claim.

- [Financial Forecast contract](FINANCIAL_FORECAST_CONTRACT.md) defines the model. [Finance workbook](FF2_WORKBOOK.md) covers inputs and the live view.
- [Finance desktop](FF3_DESKTOP.md) describes the desktop integration. The [FF-3 handoff](FF3_HANDOFF.txt) records verification at the time of delivery.

## Release and packaging

- [2.4.0 controlled pilot](CONTROLLED_PILOT.md) covers supported machines, installer identity, rollback and release gates.

- [Release checklist](RELEASE_CHECKLIST.md) covers verification gates. The [pre-production freeze](PR1_PRE_PRODUCTION_FREEZE.md) records its scope and exit criteria.
- [Windows packaging](../packaging/windows/README.md) and the [portable build contract](WIN1_WINDOWS_PORTABLE_BUILD.md) describe the distribution layout.
- [Windows build guide](../packaging/windows/WINDOWS_BUILD_GUIDE.md) and [installer build procedure](../packaging/windows/BUILD_INSTALLER.md) cover the build steps.
- [Portable validation](../packaging/windows/WIN2_CHECKLIST.md) and [installer acceptance](../packaging/windows/WIN3_CHECKLIST.md) cover clean-machine and installation checks.
- [WIN-REL-1 procedure](../packaging/windows/WIN_REL_1.md) and [WIN-REL-2 record](../packaging/windows/WIN_REL_2.md) document the respective Windows builds.
- [macOS packaging notes](../packaging/macos/README.md) describe the Intel build kit, mounted checks and trust limits.

## Regression references

- [Three-file chart regression](regressions/009_THREE_FILE_CHART_REGRESSION.md) documents chart root causes and workbook ownership.

## Historical documentation

The [archive landing page](history/README.md) points to current authorities. The [historical index](history/INDEX.md) lists milestone notes, freezes, handoffs, acceptance records and legacy manuals. Historical records describe their own point in time.
