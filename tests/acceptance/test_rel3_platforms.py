"""Exercise both accepted desktop routes without a real GUI or external launch."""
from pathlib import Path
from unittest.mock import Mock
import pytest
from progress_studio.presentation.gui import app


@pytest.mark.parametrize("platform,modifier", [("win32", "Control"), ("darwin", "Command")])
def test_shortcut_routes(monkeypatch, platform, modifier):
    monkeypatch.setattr(app.sys, "platform", platform)
    monkeypatch.setattr(app, "install_native_controls", Mock())
    gui = Mock()
    app.ProgressStudioDesktopApp._bind_shortcuts(gui)
    routes = {call.args[0]: call.args[1] for call in gui.bind.call_args_list}
    event = object()
    for key, action in zip(("o", "s", "Shift-S", "z", "f"),
                           ("open_project", "save_project", "save_project_as", "undo_mapping", "search")):
        routes[f"<{modifier}-{key}>"](event)
        gui._route_command.assert_called_with(event, action)
    assert {"<F11>", "<Escape>", "<Delete>"} <= routes.keys()


@pytest.mark.parametrize("platform", ["win32", "darwin"])
def test_open_output_literal(monkeypatch, platform):
    target = Path('folder with spaces') / '\\u0e07\\u0e32\\u0e19 $(echo x) & report.xlsx'
    start, run, shell = Mock(), Mock(), Mock()
    monkeypatch.setattr(app.sys, "platform", platform)
    monkeypatch.setattr(app.os, "startfile", start, raising=False)
    monkeypatch.setattr(app.subprocess, "run", run)
    monkeypatch.setattr(app.os, "system", shell)
    app.ProgressStudioDesktopApp._open_path(target)
    shell.assert_not_called()
    if platform == "darwin":
        run.assert_called_once_with(["/usr/bin/open", str(target.absolute())], check=True)
        start.assert_not_called()
    else:
        run.assert_not_called()
        start.assert_called_once_with(str(target))
