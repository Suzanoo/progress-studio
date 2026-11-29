from openpyxl import load_workbook
from progress_studio.services.rebuild_service import WorkbookRebuildEngine
from progress_studio.services.monthly_main_service import MonthlyMainService
from tests.integration.rebuild.test_progress_rebuild_engine import _full_rebuild_fixture


def test_create_and_snapshot_live_rebuild_share_kpi_and_preserve_inputs(tmp_path):
    source = _full_rebuild_fixture(tmp_path / 'source.xlsx')
    snapshot = tmp_path/'snapshot.xlsx'
    live = tmp_path/'live.xlsx'
    created = tmp_path/'created.xlsx'
    engine = WorkbookRebuildEngine()
    engine.rebuild_progress(source,snapshot)
    engine.rebuild_live_progress(source,live)
    MonthlyMainService().build(snapshot,created)
    for path in (snapshot,live,created):
        wb = load_workbook(path)
        assert wb['Dashboard']['K9'].value == 'SV(t) — DAYS'
        assert 'ROUNDUP(_KPI1_ES!N6,0)' in wb['Dashboard']['K10'].value
        assert wb['_KPI1_ES'].sheet_state == 'veryHidden'
        assert wb['_KPI1_ES']['N6'].value == '=IF(ISNUMBER(N5),N5-Dashboard!$K$5,"")'
        assert wb['Payment Input']['A1'].value == 'KEEP_PAYMENT_INPUT'
        assert wb['Payment']['A1'].value == 'KEEP_PAYMENT'
        assert wb['User Notes']['A1'].value == 'KEEP_USER_NOTES'
        assert any("'progress'!" in str(c.value) for row in wb['_KPI1_ES'] for c in row)
        assert any('main' in str(c.value).lower() for c in wb['progress']['C' if path==live else 'E'][1:])
        assert wb.calculation.calcOnSave is True
        assert wb['Dashboard']['G5'].value in ('Weekly','Monthly')
        wb.close()
    # Rebuilding again replaces the owned helper, never creates duplicate caches.
    again = tmp_path/'again.xlsx'
    engine.rebuild_progress(snapshot,again)
    wb=load_workbook(again)
    assert wb.sheetnames.count('_KPI1_ES') == 1
