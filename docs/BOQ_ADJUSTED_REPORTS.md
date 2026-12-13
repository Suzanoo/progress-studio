# BWR-2 — Adjusted BOQ Payment Plan Word reports

Status: accepted and integrated at `bwr2-adjusted-boq-word-reports-stable` (4f4aeb2).
Baseline: `64f904f6f8b30058b16bac9ac16593a386e85a3b`.
BWR-0 and BWR-1 are accepted and closed; BWR-1 stable reference is
`bwr1-boq-editable-plan-stable`. This document extends the existing
[BOQ Word reporting contract](BOQ_PAYMENT_EXPORT.md); it does not change
[editable workbook behavior](BOQ_EDITABLE_PLAN.md).

## Choose the source

Payment Workspace → BOQ Payment → Word reports has two explicit source choices:

- **Original BOQ Payment Projection**: existing saved Project Session, Payment
  Workbook and optional compatible BOQ revision workflow.
- **Adjusted BOQ Payment Plan**: one compatible BWR-1 `.xlsx` workbook. Edit leaf
  `Cumulative %`, press F9, save and close Excel before reviewing. A session or
  rebuilt Activity Payment source is not required for this independent revision.

The source appears in selection, preview, document title/source notes and reviewed
file SHA256. Adjusted filenames have an `ADJUSTED_` prefix. Selection files are
bound to both source type and exact file revision. Changing source clears the
reviewed selection. Failed adjusted review never falls back to original values.
BOQ tree selection, date/period preview, paired Period/Cumulative export, revision
acknowledgment for original sources and new-output-folder safeguards are retained.
Technical validation details remain English, as in existing source diagnostics;
source controls and preparation helper text support ENG/THA.

## Compatibility and calculation validation

The read-only adapter accepts schema `boq-adjusted-plan-v1` and checks required
sheet/reference structure, unique leaf identities/order, frozen BOQ descriptions,
WBS/Amount, original mapping shares/status, period IDs/order and payment dates.
Original projection reference cells and `_BP_Data` are retained; no original
source files are reconstructed, synchronized or modified. The reviewed adjusted
file and its SHA256 retain the complete original trace. Workbook protection is
accidental-edit protection, not authentication: coordinated edits to all reference
copies cannot be proven against an external original using this standalone file.

Raw editable leaf values must be blank or numeric 0–100%. Formulas, Boolean/text
and out-of-range entries are rejected, including pasted invalid values. Formula
structure and saved numeric/unknown results are checked against the accepted
BWR-1 calculation contract for every leaf, hierarchy row and known-total headline.
Benign formula spelling differences (sheet quoting, absolute addresses, function
prefixes and singleton ranges) are normalized; altered calculations are rejected.
External dependencies and macro-bearing packages are unsupported.

Missing, error or inconsistent saved results block reporting with a recalculation
recovery message. Use F9; if necessary use Excel full calculation, save and close,
then select the file again. Broken identity/formula structure requires an intact
BWR-1 revision; preserve adjustments separately before re-exporting. No automatic
repair or migration occurs. The adapter does not calculate Excel formulas or write
new caches. It independently derives Decimal report values from validated inputs,
then verifies saved formula results within binary-floating-point tolerances
(maximum of 1e-7 monetary / 1e-12 percentage absolute and 1e-12 relative).

Consistency is verified, **not the time or application of the last calculation**.
OOXML cannot guarantee that Excel F9 was performed. A stale cache that remains
numerically identical is indistinguishable and produces the same report values.
A raw newly exported workbook without saved formula caches must be recalculated.

## Monetary and semantic contract

Cumulative % remains the sole editable source. Zero is known; blank is unknown;
missing endpoints never carry forward. Period values are adjacent cumulative
differences with zero opening basis. Money uses frozen BOQ Amount without
intermediate rounding. WBS/project percentages are amount-weighted, and selected
scope totals count each distinct leaf once. Partial known totals are explicitly
separate from complete scope totals. Full adjusted requirements can exist for
unmapped/partially mapped items without creating mapping allocations.

Zero/repeated-completion formatting and hidden sheets do not change numeric
interpretation. Negative movements remain signed in both report types. On
3 December 2026 the Product Owner confirmed the baseline **Active Rows Only =
known signed period amount != 0** for both Original and Adjusted sources.
Both positive and negative rows therefore appear. Zero is inactive, unknown is
reported in diagnostics, and totals cover the full selected scope. A selected
group with net zero may hide offsetting descendant movements; choose the leaves
or All selected rows to inspect them. This is the existing group visibility rule.
Cumulative active pages need not add up from displayed rows because inactive rows
can retain prior cumulative balances; full-scope totals are intentionally retained.

The existing negative/invalid BOQ Amount limitation remains: affected monetary
values/complete roll-ups are unavailable. This differs from a negative *payment
movement* against a valid nonnegative BOQ basis, which is fully supported.

## Verification and remaining gates

Run `python -m pytest -q tests/integration/payment/test_adjusted_boq_reports.py
 tests/integration/payment/test_boq_word_reports.py` (one command line), then the
full `python -m pytest -q` and smoke profile before handoff. The integration proof
uses LibreOffice only when installed; it is not a runtime dependency. Engineering
fixtures must be labelled as synthetic regularization, not customer-approved plans.
Native Windows Excel and Microsoft Word visual/operational acceptance remains
separate: F9/save/reopen, source controls in ENG/THA, hierarchy/period selection,
negative movements, printed pagination and clear Original/Adjusted identification.
