# Progress Studio Release Checklist

For the [controlled pilot](CONTROLLED_PILOT.md), record the source manifest, exact artifact hashes and acceptance separately from later Git and publication decisions. Keep historical acceptance evidence distinct from new builds.

This checklist is for Release Candidate / production builds. It intentionally does not carry an old fixed version number.

## Source / Git

- [ ] Working tree is clean.
- [ ] Intended release commit is tagged.
- [ ] `CHANGELOG.md` and `ROADMAP.md` are current.
- [ ] No `.venv`, pytest cache, build output, temporary workbooks or debug ZIPs are included in release source archives.

## Automated gates

Repository gate: `./scripts/check-preproduction.ps1` retains its compatibility name
and runs the behavior-directory gate plus package verification.


- [ ] Smoke tests pass.
- [ ] Relevant regression tests pass.
- [ ] Rebuild 2 x 2 matrix passes.
- [ ] Normalizer MSP/P6 equivalence gate passes.
- [ ] Editable-workbook mutation suite passes.
- [ ] Full `release` test gate passes.

## Excel compatibility

- [ ] Representative Create Progress workbook opens in Microsoft Excel without repair/recovery dialog.
- [ ] Weekly and Monthly Plan/Actual overlays render correctly.
- [ ] Dashboard reporting range excludes display margins.
- [ ] F9 / Save formula recalculation behaves as documented.
- [ ] Protection/visibility policy is correct.
- [ ] Payment-only workflow preserves Progress-owned charts/data.

## Packaging

- [ ] `scripts/check-package.ps1` passes and the built wheel contains all runtime JSON/icon resources.
- [ ] Package/runtime version metadata are consistent.
- [ ] Stable desktop/CLI entry points resolve from the built distribution.


### Windows

- [ ] Build/installer produced from a clean environment.
- [ ] Tested on clean supported Windows machine.
- [ ] Launch, file dialogs, workbook generation and logs verified.

### macOS

- [ ] App bundle produced for the supported architecture(s).
- [ ] Signing/notarization policy completed as required.
- [ ] Tested on clean supported macOS machine.

## Manual acceptance

- [ ] Small synthetic schedule.
- [ ] Representative real MSP project.
- [ ] Representative P6 project.
- [ ] Create -> Mapping -> Payment -> Excel edit -> Rebuild workflow.

## WIN-1 portable build

- [ ] Run `scripts/build-windows-portable.ps1` on Windows from the intended accepted source.
- [ ] Confirm `dist/ProgressStudio/ProgressStudio.exe` exists.
- [ ] Confirm `verify_portable.py` passes, including `--win1-smoke`.
- [ ] Double-click the portable EXE and verify Home, Create Progress, Mapping, Payment, and Rebuild workspaces open.
- [ ] Generate one Progress workbook from a known MSP/P6 input.
- [ ] Do not create an installer or customer release until WIN-2 clean-machine validation passes.

## V1.1 presentation gates

- [ ] Complete [Desktop acceptance](V1_1_PRODUCT_EXPERIENCE.md#po-desktop-acceptance-not-automated-pass).
- [ ] ENG/THA selection persists and applies only after restart; Thai/DPI/keyboard verified.
- [ ] Canonical S-curve icon appears in window, EXE, portable and installer.
- [ ] Finance sidebar/Home/Tools and AI Helper entries are hidden without deleting their engines.
- [ ] EV Activity Amount and BOQ Mapping remain valid; custom password is not introduced.
