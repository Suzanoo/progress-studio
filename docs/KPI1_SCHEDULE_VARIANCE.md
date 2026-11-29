# Dashboard Schedule Variance (Time)

The fourth card displays SV(t) = Earned Schedule date minus Selected Cutoff,
in calendar days. It inverts the complete weekly cumulative Plan curve using
linear interpolation and the latest numeric Actual observation at/before cutoff.
Changing Weekly/Monthly presentation does not change the underlying Plan curve.
The Actual Data Date is retained in the hidden `_KPI1_ES` helper (N2); it is not
the assessment date. No extrapolation is performed.

Signed whole days round away from zero. Missing/invalid data displays
`Unavailable`, independently of the unchanged first three KPI cards.
A known start before the first reporting date supplies a zero origin. Zero
achievement uses the first matching date, intermediate plateaus the last,
and full achievement the first 100% point. At least two reporting points,
valid dates and a nondecreasing numeric Plan curve are required.

Create, Snapshot Progress Rebuild and Live Progress Rebuild use the same
Excel formula renderer. `_KPI1_ES` is a reserved Dashboard-owned helper,
replaced when Dashboard is rebuilt. Main, progress calculations, chart ranges,
Payment and EV ownership are unchanged. Legacy Live inputs lacking both
S-Curve and project-summary rows retain the existing static progress fallback;
KPI-1 cannot make that pre-existing source fallback live.

The existing workbook calculation policy is preserved: manual calculation,
F9 / Calculate Now or Save to refresh; Create requests a full first-open
calculation. No Python rebuild is required for Actual edits or cutoff changes
when the source progress contract is live. Formula presence is not evidence
of Native Windows Excel acceptance; follow the delivery acceptance procedure.

Reference: Suzanoo/okd commit 98bb6de80a60d20d2271d1d79e3c0e661fbf959d,
lib/report/earnedSchedule.ts and calculateKpi.ts.
