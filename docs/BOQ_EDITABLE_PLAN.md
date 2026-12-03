# BWR-1 — Editable BOQ payment plan

Status: accepted and closed, including Native Windows Excel and final
presentation acceptance. Stable tag: `bwr1-boq-editable-plan-stable`.

BWR-1 exports an independent BOQ plan revision. Edit blue leaf cells in
`Cumulative %`, press F9 and save in native Excel. The other primary tabs are
`Period %`, `Cumulative Amount` and `Period Amount`; they have no view dropdown.
Blank means unknown, explicit zero means known zero, and blanks do not carry.
All BOQ leaves can be regularized, including partial and unmapped leaves.
Only complete original cumulative projections seed the input; incomplete values
remain blank. Mapping completeness is retained separately in `_BWR_Plan` and
the original projection/Mapping tabs. Filling a plan does not create Mapping.

Enter numeric 0–100% values. Decreases are allowed and flagged; final values
below 100% and unknown final values are identified in the row status. Formula,
text, Boolean and out-of-range inputs do not produce valid dependent money.
Validation assists entry; normalized formulas also detect invalid pasted values.
Explicit zero and repeated 100% remain visible in editable cells.

Period percentages are adjacent cumulative differences, with zero opening basis.
A missing endpoint withholds the period movement. Money uses frozen BOQ Amount,
without rounding intermediate contributions. Group totals sum distinct leaves
and require known positive-Amount descendants. Invalid monetary bases withhold
complete totals; zero-total percentages are unavailable. Known adjusted headlines
are partial known contributions, not claims of complete coverage.

`Percentage` and `Amount` remain explicitly labelled ORIGINAL PROJECTION views
for comparison and source diagnostics. Mapping selectors and protected Payment
snapshots retain their existing ownership. `_BP_Data` is unchanged evidence;
`_BWR_Plan` is protected calculation/identity support. The new schema is
`boq-adjusted-plan-v1`. Excel protection is accidental-edit protection only.

Prepare Requirements for Unmapped BOQ Items remains optional and retains the
existing BP-4 signed-period input behavior. It prepares a new source workbook;
it is not required for regularization in a new BWR-1 export.

Export always publishes a new file. There is no migration of adjusted plans,
refresh from rebuilt sources, or writeback to Activity inputs, BOQ or sessions.
Word reports preserve the original session/Payment-source workflow and offer an
explicit adjusted source through [BWR-2](BOQ_ADJUSTED_REPORTS.md). The adjusted
reader validates this saved revision without changing workbook behavior.

Verification: `python -m pytest -q tests/integration/payment/test_boq_editable_plan.py`.
The calculation proof uses LibreOffice when installed, setting auto calculation
only on disposable proof copies. Production retains the established manual/F9
policy. LibreOffice is a developer verification dependency, not an app dependency.
Native Windows Excel acceptance is mandatory: repair-free open, F9/save/reopen,
protection and outline usability, print preview and representative performance.

PO follow-up, 2 December 2026: Outline grouping remains desirable, but a
protection-related limitation is accepted for initial hands-on use. Primary
rows are initially expanded and outline levels are retained. No VBA is added.
Native Excel may prevent collapse/expand while protected; record this in
acceptance rather than hiding detail rows or claiming full outline interaction.

## Final presentation correction — Option B

| Worksheet | Numeric zero | Consecutive full completion |
| --- | --- | --- |
| Cumulative % | Visible | Visible |
| Period % | Hidden by number format | Not applicable |
| Cumulative Amount | Hidden by number format | First visible; consecutive repeats hidden |
| Period Amount | Hidden by number format | Not applicable |

Completion suppression is conditional formatting only, using exact numeric
comparison to the positive row BOQ Amount. Decreases and restored completion
are visible; unchanged incomplete amounts are not suppressed. The known-amount
headline additionally requires complete project amounts in both periods.
Formats react to recalculation without changing values, formulas or input rules.

Only the four primary tabs and BOQ Mapping / Activity Mapping remain visible.
Percentage, Amount, Payment Input and Payment are veryHidden; their evidence,
formulas and references are retained. _BP_Data and _BWR_Plan stay hidden.
This visibility correction supersedes the earlier visible original-view layout.
