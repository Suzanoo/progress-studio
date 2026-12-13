# BOQ Payment Workbook Export

BWR-1 adds four editable-plan/derived primary worksheets. See
[Editable BOQ payment plan](BOQ_EDITABLE_PLAN.md) for the current export workflow.
The historical seven-sheet projection layout below is retained as original
evidence within new exports; it is no longer the complete new-workbook schema.
Word reports can use [Original or Adjusted plans](BOQ_ADJUSTED_REPORTS.md).

## Accepted projection and snapshot contracts

Status: BP-1 through BP-4 accepted. TR-1 integrated at `tr1-mapping-allocation-stable` (865bba3).
Correction baseline: accepted `8de0103` (consolidated delivery).

In Payment, choose **Export BOQ Payment Workbook**. Select a saved Project Session,
current saved Payment Workbook, and optionally a compatible BOQ. Review the source
hashes/revision and diagnostics, acknowledge applicable revision differences,
then export a new `.xlsx` destination. Existing files and input aliases are refused.
Unsaved Mapping UI or Excel edits are not imported or saved implicitly.

The output contains Percentage, Amount, BOQ Mapping, Activity Mapping,
Payment Input, Payment, and hidden/protected `_BP_Data` in that order after the
authorized TR-1 worksheet separation. The first two tabs retain the same Project hierarchy. Their native
selectors choose Cumulative or Period views over immutable BP-1 numerical data.
**Select → F9 → Read/Print/Save**. Formula caches may be empty until the spreadsheet
engine calculates. These are projected Requirements, not certified payment.
No VBA, ActiveX or external workbook relationship is created.

Report grids are intentionally unprotected so native row outlines work. Accidental
report edits are recovered by re-export. The hidden snapshot is protected with the
existing workbook password; protection is not cryptographic security. The new
workbook is a derived report, not a BOQ source for BU-1. No automatic import exists.

Group summaries count distinct descendant leaf items with a fixed valid BOQ Amount
denominator. Positive-Amount incomplete/unmapped descendants prevent final group
percentages and monetary totals. Zero-Amount items retain trace/status without
changing a monetary denominator. Unknown, invalid and zero states remain distinct.
BOQ subtotal rows are context only. Duplicate WBS codes, noncontiguous descendants
and descendants preceding parents are rejected as ambiguous hierarchy.

Exact numeric zero is visually blank in report grids. Consecutive exact 100% is
suppressed only in Cumulative %. Underlying values remain numeric; near-zero and
near-100 values are not suppressed based on rounding. Period negatives are retained.
Amount provides all-period values and links to its source lineage, diagnostics and known Amount subtotals by origin. Navigation opens the target sheet. Raw period evidence remains in the protected snapshot.

Sources are hashed at Review and checked again around export. A changed source
invalidates the reviewed export. Temporary output is validated before atomic,
no-clobber publication. Cancellation during assembly discards work; cancellation
arriving after successful publication cannot retract a completed export. Sources
and existing output files are never overwritten. Unsupported filesystem hard-link
publication fails safely rather than using an unsafe overwrite fallback.

The BP-1 service retains its existing snapshot and compatibility restrictions.
BP-2 does not alter Payment Position, Rebuild, Mapping, BOQ Update, EV or XML.
Actual main palettes, existing recalculation policy and native validation are reused.
Printing uses landscape A3, repeated identifiers/headers and period page breaks;
Windows print-preview usability is an acceptance gate.

Engineer verification:
`python -m pytest -q tests/integration/payment/test_boq_payment_export.py`
followed by full `python -m pytest -q` and real NKC1 export/projection comparison.
Native Windows acceptance: open without repair; grouping/palette readability;
all view selectors + F9 + save/reopen; Mapping selections; print-preview readability.


## BP-2.1 Known Projected Amount

Amount row 5 is a frozen/repeated-print monetary summary following B3's view.
It aggregates distinct leaf known Amounts, including partial mapped contributions,
without adding hierarchy/subtotal values or redistributing unknown money.
Period mode sums signed changes with a zero opening baseline; later changes
require known endpoints for the same leaf. No known contributions displays
Unavailable rather than zero. Valid zero displays 0.00 in this summary.
The visible coverage warning is independent of color and remains for incomplete
positive-Amount or invalid-Amount descendants. The existing Project Summary
continues to withhold complete totals when coverage is incomplete.
No Activity input, BP-1 mathematics or Payment eligibility is changed.


## BP-3 Payment informational snapshots

Export requires the selected source workbook to contain both `Payment Input` and
`Payment`. Both are protected read-only saved-value snapshots, never new editable
Payment inputs and never a second Payment engine. Source content stays at its
original coordinates. A snapshot banner and source/hash note replace the A1 title;
other labels, Thai text, styles, periods, numeric zeros, negative values, saved
blank strings, merged ranges, row/column dimensions and outline levels are retained.
Cached source error values are preserved and counted in Review diagnostics.

No cell formulas, data validations or hyperlinks are copied to these snapshots.
Local conditional formatting may use frozen same-sheet helper values exclusively;
this preserves source warning/100% presentation without live business calculations.
Dependent names/foreign-sheet formatting fail closed. Source pictures are retained.
Charts use literal cached series; missing chart caches or unsupported DrawingML
shapes fail closed instead of silently dropping content. No external links,
macros or source table controls are imported. Snapshot protection can restrict
native outline interaction; grouped rows are expanded so all saved Activity detail
remains readable. Hidden helper columns and manually hidden ungrouped rows retain
the source state. Frozen panes use actual split coordinates, not a scrolled
origin. For recognized Activity headers, an oversized frozen body is reduced to
the header so expanded static detail remains readable; initial view returns to
the first unfrozen cell. Source files and cell coordinates are unchanged.

Missing formula caches block review/export with a precise cell and instruction to
recalculate/save the source first. A genuine saved empty string is a valid blank,
not a missing cache or numeric zero. Numeric cache freshness cannot be established
from XLSX alone: Review, Amount diagnostics and snapshot banners explicitly say it is unverified.
Even if a stored value is stale, export never silently recalculates Payment or
substitutes a derived projection. Recalculate/save the selected source before
export; edits to source after Review invalidate export via existing source hashes.
Snapshot values remain fixed after report dropdown/F9 changes. To update them,
edit/save/Rebuild the source Payment workbook as appropriate, then re-export.

BP-3 is an incremental package on top of the exact BP-2.1 package. Source integrity,
revision acknowledgement, cancellation and no-overwrite publication remain owned
by the existing export service. The two original report worksheets remain
unprotected for grouping; snapshot tabs and internal data are protected.

## BP-3.1 Known Projected Percentage

Percentage row 5 uses the same BP-2.1 known monetary results divided by the
complete Total BOQ Amount: all distinct catalog leaf items, including unmapped
and partial items, excluding subtotals. Cumulative and signed Period modes use
that same fixed denominator. Negative changes are retained. This is known
projected contribution, not complete project progress or certified payment.
The independent coverage warning remains visible even when a number is available.

Missing, invalid, non-finite or negative leaf Amounts make the denominator
unavailable. Zero total Amount also produces Unavailable, never a fabricated zero
percentage. An unavailable numerator remains Unavailable; valid numeric zero
shows 0.0% in this headline (body zero formatting remains unchanged). First exact
completion is visible, consecutive exact completion is visually suppressed only
in Cumulative %, and a return after a decrease is visible. Exact Decimal completion
flags prevent near-100 values from being suppressed after float conversion.

Normalization is stored in protected `_BP_Data`; Excel only selects a snapshot
vector through B3. Invalid selectors show Invalid view. Row 5 remains outside
outline groups and inside frozen/repeated print headers. The report worksheets,
Amount summary, Payment snapshots and source/export safeguards are unchanged.
P6 Payment Input WBS and BOQ report hierarchy differ; their percentages need not match.

Verification: run `tests/integration/payment/test_boq_percentage_summary.py`, the
existing known-totals/export/snapshot tests, full regression, and real NKC1 proof.
Native Excel: inspect row 5 and coverage, switch both views with F9 and save/reopen,
check print titles/grouping, and confirm unchanged Amount and Payment snapshots.

## BP-3.2 Cumulative Amount completion display

Amount body rows hide consecutive exact completed values only in Cumulative
Amount mode. The first completion, a genuine decrease and a return to completion
remain visible. Underlying amounts/formulas remain unchanged. Period Amount is
unchanged. Exact Decimal flags are snapshotted before conversion to Excel numbers;
rounded near-completion never establishes completion.

A leaf requires a valid positive Amount and complete projection at exactly 100%.
Groups/project rows additionally require all positive descendant leaves to be
exactly complete; incomplete known contributions cannot imply completion. Zero
Amount alone cannot establish completion. Existing zero/unavailable display and
warnings remain intact. The Known Projected Amount headline (row 5) deliberately
stays visible: it measures known contributions, not a complete-project state.
No Payment Input, Payment snapshots, Mapping or projection mathematics changes.

## BP-4 manual planned BOQ requirements

See [BOQ_MANUAL_REQUIREMENTS.md](BOQ_MANUAL_REQUIREMENTS.md) for the accepted Prepare → Input → Save → Export workflow, disjoint manual origin, Row 5 combined known planned contributions, revision/conflict safeguards and coverage diagnostics. The BP-3 values-only Payment snapshots are preserved; TR-1 adds dedicated Mapping worksheets.

## TR-1 Mapping inspection

BOQ Mapping and Activity Mapping each have an independent B2 selector. Select an identity and press F9. Each detail line shows the original saved share and the BOQ leaf Amount multiplied by that share. Both views reference the same immutable allocation. Display uses two decimals and totals use unrounded allocations.

BOQ Mapping row 7 shows total share and allocated Amount. Partial mapping uses only the saved shares. Activity Mapping row 7 shows only the total Amount, because each share has its own BOQ basis. Missing or invalid monetary bases make affected allocations and their totals unavailable. Where there are no saved relationships the allocation total is zero and the status explains the empty list. Manual BOQ requirements do not create relationships. The lookup ranges include the complete fan-out of the selected identity.

Export a new workbook for the current layout, which retains the seven projection sheets alongside the editable plan and its supporting data. Existing exports retain their saved layout. The Amount diagnostics link opens an appendix outside the normal report print area. Source diagnostics and mapped/manual subtotals can be inspected there without selecting a period.

## BOQ Payment Plan Word reports

In Payment Workspace → BOQ Payment, choose **Word reports…**. Select **Original
BOQ Payment Projection** for the following existing workflow. For **Adjusted BOQ
Payment Plan**, see [BWR-2 source and validation contract](BOQ_ADJUSTED_REPORTS.md).
Select the saved
Project Session and Payment Workbook. A compatible BOQ revision is optional.
Save Excel edits before opening the source. Browse the BOQ tree, or search by
code or description. Click a row or press Space to toggle selection. Checking a
group counts every descendant leaf. An explicitly checked child inside it is
explanatory. The scope summary counts each distinct leaf once. Save/restore the
selection as JSON against the exact reviewed source revisions.

Choose **Review plan**. Switch between Period and Cumulative and inspect any
payment period, the source details and any revision difference. Period headings
show the supplied BOQ payment date, or just the period ID. Acknowledge a reviewed revision difference,
then export both editable Word documents into a new folder. Both files use the
same review. Cancellation, stale inputs and existing destination folders require
a fresh export. Edits to the Word files are local document edits.

Complete selected scope requires the accepted BOQ complete values. Known
contribution uses determinable mapped and manual amounts and the full selected
basis. Invalid denominators remain unavailable. A manual period after a gap
may be known even when the cumulative history remains incomplete. Signed
negative movement is printed explicitly. All selected rows also prints confirmed zeros. The first exact monetary completion
is visible. Repeated exact completion of a detail or complete selected scope
is marked **Still complete** with a dash in both cumulative value columns.
A decrease and a subsequent return are visible. A near-complete value which
would round to 100.00% is displayed as <100%. The known-contribution headline
uses the same dash only when the scope independently proves repeated exact
completion and the headline equals its full basis in both periods. A partial
known subtotal cannot trigger suppression. Period reports show
signed movements without suppression. Use the BOQ Excel trace for underlying
shares, source positions and diagnostics.


In BOQ Word review, **Active rows only** is the default for both documents.
Each selected group or item appears on a period page when its signed Period
Planned Amount is known and nonzero before display rounding. The cumulative
view shows that active row’s cumulative values. Complete and known totals
still cover the full selection. An empty active list shows **No payment
activity**. Unknown period amounts are identified in Source details and the
Word source notes. **All selected rows** restores the full detail table for
both documents, including the existing repeated-completion display.
