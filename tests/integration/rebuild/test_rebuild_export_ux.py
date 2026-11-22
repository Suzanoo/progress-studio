from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

from progress_studio.presentation.gui.app import ProgressStudioDesktopApp

from tests._paths import REPO_ROOT


ROOT = REPO_ROOT


def test_lw0_sidebar_removes_standalone_export_workspace() -> None:
    source = (ROOT / "progress_studio/presentation/gui/app.py").read_text(encoding="utf-8")

    assert '("export", "⇧", "Export")' not in source
    assert 'label="Export Workspace"' not in source
    assert 'def _build_export_workspace' not in source
    assert '("rebuild", "↻", "Rebuild")' in source


def test_lw0_mapping_export_is_owned_by_mapping_workspace_only() -> None:
    source = (ROOT / "progress_studio/presentation/gui/app.py").read_text(encoding="utf-8")

    start = source.index("    def _build_import_workspace")
    end = source.index("    def _build_mapping_workspace", start)
    create_block = source[start:end]
    assert "Export Mapped Workbook" not in create_block
    assert "text=tr('Go to Mapping')" in create_block

    assert "self.mapping_menu.add_command(label=tr('ux2.export'), command=self._defer_mapping('export_workbook'))" in source
    mapping = SimpleNamespace(winfo_children=lambda: [], export_workbook=Mock())
    app = SimpleNamespace(current_workspace="import", amount_mapping=mapping, _show_workspace=Mock())
    export = ProgressStudioDesktopApp._defer_mapping(app, "export_workbook")
    export()
    app._show_workspace.assert_called_once_with("mapping")
    mapping.export_workbook.assert_not_called()
    app.current_workspace = "mapping"
    export()
    mapping.export_workbook.assert_called_once_with()


def test_lw0_rebuild_ui_separates_output_mode_from_scope() -> None:
    source = (ROOT / "progress_studio/presentation/gui/rebuild.py").read_text(encoding="utf-8")

    assert "Output Mode" in source
    assert "Snapshot Workbook" in source
    assert "Live Workbook" in source
    assert "Target" in source
    assert "text=tr('Progress')" in source
    assert "text=tr('Payment')" in source
    assert "output_mode_var" in source
    assert "mode_var" in source


def test_lw0_output_modes_keep_explicit_routing_contract() -> None:
    source = (ROOT / "progress_studio/presentation/gui/rebuild.py").read_text(encoding="utf-8")

    # LW-7 activates Live Progress through a dedicated engine path. The original
    # LW-0 safety intent remains: Live must never silently fall through Snapshot.
    assert "rebuild_live_progress" in source
    assert 'output_mode == "live"' in source
    assert "rebuild_progress" in source
    assert "rebuild_payment" in source
    assert "rebuild_live_payment" in source
