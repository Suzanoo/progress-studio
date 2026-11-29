"""KPI-1 numerical cases can run against LibreOffice with KPI1_SOFFICE set.
This is independent recalculation evidence, not Native Windows Excel acceptance.
"""
import os
import subprocess
from datetime import datetime, timedelta
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from progress_studio.infrastructure.excel.schedule_variance_workbook import build_schedule_variance

# day offsets, cumulative percentages, observed Actual, cutoff, optional start,
# expected raw SV(t). Identical cases are supplied to the pinned OKD source.
CASES = [
    ("exact", [0,10,20], [0,50,100], [None,50,None], 10, None, 0),
    ("interpolation", [0,10,20], [0,50,100], [None,26,None], 10, None, -4.8),
    ("behind", [0,10,20], [0,50,100], [None,25,None], 20, None, -15),
    ("ahead", [0,10,20], [0,50,100], [None,76,None], 10, None, 5.2),
    ("negative_fraction", [0,10,20], [0,50,100], [None,24,None], 10, None, -5.2),
    ("cutoff_advance1", [0,10,20], [0,50,100], [None,50,None], 17, None, -7),
    ("cutoff_advance2", [0,10,20], [0,50,100], [None,50,None], 24, None, -14),
    ("future_excluded", [0,10,20], [0,50,100], [0,25,100], 10, None, -5),
    ("no_actual", [0,10,20], [0,50,100], [None,None,None], 20, None, None),
    ("invalid_actual", [0,10,20], [0,50,100], [0,101,None], 20, None, None),
    ("missing_plan", [0,10,20], [0,None,100], [0,50,None], 20, None, None),
    ("decreasing_plan", [0,10,20], [0,60,50], [0,50,None], 20, None, None),
    ("invalid_plan", [0,10,20], [0,50,101], [0,50,None], 20, None, None),
    ("unbracketed", [0,10,20], [20,50,100], [0,10,None], 20, None, None),
    ("above_last", [0,10,20], [0,20,50], [0,70,None], 20, None, None),
    ("origin", [0,10,20], [20,50,100], [0,10,None], 10, -10, -15),
    ("zero_first", [0,10,20], [0,0,100], [None,0,None], 10, None, -10),
    ("plateau_last", [0,10,20,30], [0,50,50,100], [None,50,None,None], 10, None, 10),
    ("full_first", [0,10,20], [0,100,100], [None,100,None], 20, None, -10),
    ("single_point", [0], [50], [50], 0, None, None),
    ("duplicate_dates", [0,10,10], [0,50,100], [0,50,None], 20, None, None),
    ("zero_origin", [0,10,20], [20,50,100], [0,None,None], 10, -10, -20),
]
BASE = datetime(2026,1,1)


def make_case(case, scale=1):
    name, dates, plan, actual, cutoff, start, expected = case
    wb = Workbook()
    ws = wb.active
    ws.title = "progress"
    ws.append(["Date", "Plan", "Actual"])
    for d,p,a in zip(dates,plan,actual):
        ws.append([BASE+timedelta(days=d), None if p is None else p/scale,
                   None if a is None else a/scale])
    dash = wb.create_sheet("Dashboard")
    dash['K5'] = BASE+timedelta(days=cutoff)
    dash['K10'] = build_schedule_variance(wb, list(range(2,len(dates)+2)),
        {"date":1,"plan":2,"actual":3}, scale=scale,
        start=None if start is None else BASE+timedelta(days=start))
    return wb


@pytest.mark.parametrize("scale", [1,100])
def test_live_dependencies_and_rounding(scale):
    wb = make_case(CASES[1], scale)
    assert "'progress'!C3" in wb['_KPI1_ES']['C4'].value
    assert f'*{scale}' in wb['_KPI1_ES']['C4'].value
    assert 'Dashboard!$K$5' in wb['_KPI1_ES']['D4'].value
    assert 'Dashboard!$K$5' in wb['_KPI1_ES']['N6'].value
    assert 'ROUNDUP' in wb['Dashboard']['K10'].value
    assert 'E10' not in wb['Dashboard']['K10'].value


@pytest.fixture(scope="module")
def recalculated(tmp_path_factory):
    exe = os.environ.get('KPI1_SOFFICE')
    if not exe:
        pytest.skip('Set KPI1_SOFFICE for independent spreadsheet recalculation')
    root = tmp_path_factory.mktemp('kpi1_recalc')
    out = root/'out'; out.mkdir()
    combined = Workbook(); combined.remove(combined.active)
    for index, case in enumerate(CASES):
        for scale in (1,100):
            source = make_case(case,scale)
            names = {name: f'C{index}_{scale}_{name}' for name in source.sheetnames}
            for sheet in source:
                target = combined.create_sheet(names[sheet.title])
                for row in sheet:
                    for cell in row:
                        value = cell.value
                        if isinstance(value,str) and value.startswith('='):
                            for old,new in names.items():
                                value = value.replace(old+'!',new+'!').replace("'"+old+"'!","'"+new+"'!")
                        target.cell(cell.row,cell.column,value).number_format = cell.number_format
    path = root/'all_cases.xlsx'; combined.save(path)
    result = subprocess.run([exe, '-env:UserInstallation='+ (root/'profile').as_uri(),
        '--headless','--convert-to','xlsx','--outdir',str(out),str(path)],
        capture_output=True,text=True,timeout=120)
    assert result.returncode == 0, result.stderr
    assert (out/path.name).is_file()
    return out/path.name


@pytest.mark.parametrize("case", CASES, ids=[c[0] for c in CASES])
@pytest.mark.parametrize("scale", [1,100])
def test_recalculated_parity_cases(recalculated,case,scale):
    import math
    wb = load_workbook(recalculated,data_only=True)
    prefix = f'C{CASES.index(case)}_{scale}_'
    raw = wb[prefix+'_KPI1_ES']['N6'].value
    display = wb[prefix+'Dashboard']['K10'].value
    expected = case[-1]
    if expected is None:
        assert raw in (None, '')
        assert display == 'Unavailable'
    else:
        assert raw == pytest.approx(expected,abs=1e-8)
        rounded = math.copysign(math.ceil(abs(expected)),expected) if expected else 0
        assert display == (f'{rounded:+.0f}' if rounded else '0')+' days'


def test_missing_project_start_reference_does_not_become_excel_zero():
    wb=make_case(CASES[0])
    wb['progress']['D2']=None
    build_schedule_variance(wb,[2,3,4],{'date':1,'plan':2,'actual':3},start="'progress'!D2")
    assert wb['_KPI1_ES']['N4'].value == "=IF(ISNUMBER('progress'!D2),'progress'!D2,\"\")"
