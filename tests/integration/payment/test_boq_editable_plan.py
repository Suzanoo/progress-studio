"""BWR-1 structural contracts and real spreadsheet-engine calculation proof."""
import shutil
import subprocess
from dataclasses import replace
import pytest
from openpyxl import load_workbook
from progress_studio.infrastructure.excel.boq_payment_workbook import render
from progress_studio.infrastructure.excel.boq_editable_plan import regularize, SHEETS
from tests.unit.payment.test_boq_payment_projection import run

@pytest.mark.parametrize('shares',[(60,40),(60,),()])
def test_editability_preserves_original_mapping(shares):
    projection=run(shares=shares);w=render(projection)
    original=[tuple(c.value for c in row) for row in w['_BP_Data']]
    regularize(w,projection)
    assert w.sheetnames[:4]==list(SHEETS)
    assert all(not d.hidden for name in SHEETS for d in w[name].row_dimensions.values())
    assert all(w[s].freeze_panes=='G8' and w[s].print_title_rows=='$1:$7' for s in SHEETS)
    assert not w['Cumulative %']['G9'].protection.locked
    assert w['Cumulative %']['G8'].protection.locked
    assert w['Cumulative Amount']['G9'].protection.locked
    assert w['Cumulative %']['G9'].value == (0.12 if len(shares)==2 else None)
    assert original==[tuple(c.value for c in row) for row in w['_BP_Data']]
    assert all(not any(str(v.sqref)=='B3' for v in w[s].data_validations.dataValidation) for s in SHEETS)
    w.close()

@pytest.mark.parametrize('inputs,cumulative,period',[
    ([0,.5,1],[0,50,100],[0,50,50]),
    ([None,.5,1],['Unavailable',50,100],['Unavailable','Unavailable',50]),
    ([1,.4,1],[100,40,100],[100,-60,60]),
    ([1,1,1],[100,100,100],[100,0,0]),
    ([.5,.5,.5],[50,50,50],[50,0,0]),
    ([1,1,.4],[100,100,40],[100,0,-60]),
    ([0,None,0],[0,'Unavailable',0],[0,'Unavailable','Unavailable']),
    ([1.1,.5,1],['Unavailable',50,100],['Unavailable','Unavailable',50]),
    (['bad',.5,1],['Unavailable',50,100],['Unavailable','Unavailable',50]),
    (['=1/0',.5,1],['Unavailable',50,100],['Unavailable','Unavailable',50]),
])
def test_recalculated_inputs_and_money(tmp_path,inputs,cumulative,period):
    engine=shutil.which('soffice')
    if not engine:pytest.skip('LibreOffice engineering proof requires soffice; native Excel remains separate')
    w=regularize(render(run()),run())
    for c,v in enumerate(inputs,7):w['Cumulative %'].cell(9,c,v) if v is not None else setattr(w['Cumulative %'].cell(9,c),'value',None)
    # Evaluate the actual conditional-format predicate in disposable helper cells.
    from openpyxl.formula.translate import Translator
    for position, c in enumerate(('H', 'I'), 26):
        rule = w['Cumulative Amount'].conditional_formatting[f'{c}8:{c}9'][0]
        w['Cumulative Amount'].cell(9, position, Translator('='+rule.formula[0], origin=f'{c}8').translate_formula(f'{c}9'))
    w.calculation.calcMode='auto'  # Engineering conversion forces recalculation, unlike production F9 policy.
    source=tmp_path/'input.xlsx';w.save(source);w.close()
    out=tmp_path/'recalculated';out.mkdir()
    result=subprocess.run([engine,'-env:UserInstallation='+ (tmp_path/'profile').as_uri(),'--headless','--convert-to','xlsx','--outdir',str(out),str(source)],capture_output=True,text=True,timeout=60)
    assert result.returncode==0,result.stdout+result.stderr
    w=load_workbook(out/'input.xlsx',data_only=True)
    for sheet,expected in [('Cumulative Amount',cumulative),('Period Amount',period)]:
        actual=[w[sheet].cell(9,c).value for c in range(7,10)]
        for a,e in zip(actual,expected):assert a==e if isinstance(e,str) else a==pytest.approx(e)
        for c,e in enumerate(expected,7):
            a=w[sheet].cell(8,c).value
            assert a==e if isinstance(e,str) else a==pytest.approx(e)
    assert w['Percentage']['G9'].value==pytest.approx(.12)
    assert [w['Cumulative Amount'].cell(9,c).value for c in (26,27)] == [inputs[0]==1 and inputs[1]==1, inputs[1]==1 and inputs[2]==1]
    w.close()

def test_weighted_multi_leaf_rollup_recalculates(tmp_path):
    from decimal import Decimal
    from tests.unit.payment.test_boq_payment_projection import item, payment
    from progress_studio.domain.boq_payment_projection import project
    engine=shutil.which('soffice')
    if not engine:pytest.skip('LibreOffice engineering proof requires soffice')
    a=item('a',Decimal(100));b=replace(item('b',Decimal(300)),wbs='1.2')
    projection=project((a,b),(),payment(),('A','B'))
    w=regularize(render(projection),projection)
    for r,values in [(9,[.5,.25,1]),(10,[1,.5,.5])]:
        for c,v in enumerate(values,7):w['Cumulative %'].cell(r,c,v)
    w.calculation.calcMode='auto';source=tmp_path/'weighted.xlsx';w.save(source);w.close()
    out=tmp_path/'out';out.mkdir()
    result=subprocess.run([engine,'-env:UserInstallation='+(tmp_path/'profile').as_uri(),'--headless','--convert-to','xlsx','--outdir',str(out),str(source)],capture_output=True,text=True,timeout=60)
    assert result.returncode==0,result.stderr
    w=load_workbook(out/'weighted.xlsx',data_only=True)
    assert [w['Cumulative Amount'].cell(8,c).value for c in range(7,10)]==pytest.approx([350,175,250])
    assert [w['Period Amount'].cell(8,c).value for c in range(7,10)]==pytest.approx([350,-175,75])
    assert [w['Cumulative %'].cell(8,c).value for c in range(7,10)]==pytest.approx([.875,.4375,.625])
    assert sum(w['Period Amount'].cell(8,c).value for c in range(7,10))==pytest.approx(250)
    assert 'Unmapped' in w['_BWR_Plan']['E9'].value
    w.close()


def test_presentation_only_and_visibility(tmp_path):
    from unittest.mock import patch
    from progress_studio.infrastructure.excel.boq_editable_plan import apply_presentation
    with patch('progress_studio.infrastructure.excel.boq_editable_plan.apply_presentation'):
        w=regularize(render(run()),run())
    for name in ('Payment Input','Payment'):
        w.create_sheet(name)['A1']='preserved snapshot'
    before={s.title: {(c.coordinate): (c.value,c.data_type,c.protection.locked) for row in s for c in row} for s in w}
    input_formats={c.coordinate:c.number_format for row in w['Cumulative %'] for c in row}
    apply_presentation(w,9,3)
    assert before=={s.title: {c.coordinate:(c.value,c.data_type,c.protection.locked) for row in s for c in row} for s in w}
    assert input_formats=={c.coordinate:c.number_format for row in w['Cumulative %'] for c in row}
    assert [s.title for s in w if s.sheet_state=='visible']==list(SHEETS)+['BOQ Mapping','Activity Mapping']
    assert all(w[n].sheet_state=='veryHidden' for n in ('Percentage','Amount','Payment Input','Payment'))
    assert w['_BP_Data'].sheet_state==w['_BWR_Plan'].sheet_state=='hidden'
    for name in SHEETS[1:]:
        assert w[name]['G9'].number_format.split(';')[2]=='""'
        assert w[name]['G5'].number_format.split(';')[2]=='""'
    assert w['Cumulative %']['G9'].number_format.split(';')[2]=='0.0%'
    assert not any(str(r.sqref).startswith('G') for r in w['Cumulative Amount'].conditional_formatting)
    w.save(tmp_path/'presentation.xlsx');w.close()
    reopened=load_workbook(tmp_path/'presentation.xlsx')
    assert reopened['Cumulative Amount'].conditional_formatting['H8:H9'][0].dxf.numFmt.formatCode==';;;'
    reopened.close()
