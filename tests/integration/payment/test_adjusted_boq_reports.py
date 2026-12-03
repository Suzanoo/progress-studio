"""Adjusted sources: independent cache fixtures plus real spreadsheet proof."""
from dataclasses import replace
from decimal import Decimal as D
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET
import json
import shutil
import subprocess
import pytest
from docx import Document
from openpyxl import load_workbook
from progress_studio.services.adjusted_boq_report import AdjustedBOQReportService
from progress_studio.services.boq_payment_export import BOQPaymentExportService, digest
from progress_studio.services.boq_word_report import BOQReportCatalog, export_boq_reports
from progress_studio.services.payment_plan_export import ExportCancelled
from tests.integration.payment.test_boq_payment_export import reviewed
from tests.unit.payment.test_boq_payment_projection import run

NS={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
TAG='{'+NS['s']+'}'


def patch_cells(path,changes):
    """Test-only OOXML edits preserve unrelated cached formula results."""
    with ZipFile(path) as z:parts={n:z.read(n) for n in z.namelist()}
    rel={x.attrib['Id']:x.attrib['Target'] for x in ET.fromstring(parts['xl/_rels/workbook.xml.rels'])}
    for sheet in ET.fromstring(parts['xl/workbook.xml']).find('s:sheets',NS):
        name=sheet.attrib['name']
        if name not in changes:continue
        target=rel[sheet.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']]
        target=target.lstrip('/') if target.startswith('/') else 'xl/'+target
        root=ET.fromstring(parts[target]);cells={c.attrib['r']:c for c in root.findall('.//s:sheetData/s:row/s:c',NS)}
        for coordinate,(kind,value) in changes[name].items():
            cell=cells.get(coordinate)
            if cell is None:
                rowid=''.join(x for x in coordinate if x.isdigit())
                row=next(x for x in root.findall('s:sheetData/s:row',NS) if x.attrib['r']==rowid)
                cell=ET.SubElement(row,TAG+'c',{'r':coordinate});cells[coordinate]=cell
            if kind=='formula':
                f=cell.find('s:f',NS)
                if f is None:f=ET.SubElement(cell,TAG+'f')
                f.text=value.lstrip('=');continue
            if kind=='input':
                for child in list(cell):cell.remove(child)
            else:
                for child in list(cell):
                    if child.tag!=TAG+'f':cell.remove(child)
            cell.attrib.pop('t',None)
            if value is None:continue
            if isinstance(value,str):
                if kind=='input':
                    cell.set('t','inlineStr');ET.SubElement(ET.SubElement(cell,TAG+'is'),TAG+'t').text=value
                else:cell.set('t','str');ET.SubElement(cell,TAG+'v').text=value
            elif isinstance(value,bool):
                cell.set('t','b');ET.SubElement(cell,TAG+'v').text='1' if value else '0'
            else:ET.SubElement(cell,TAG+'v').text=str(value)
        parts[target]=ET.tostring(root)
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        for name,data in parts.items():z.writestr(name,data)


def fixture_plan(tmp_path,values=(D('1'),D('.5'),D('1')),amount=D('100'),shares=(60,40)):
    path=tmp_path/'plan.xlsx';projection=run(amount=amount,shares=shares)
    BOQPaymentExportService().export(reviewed(tmp_path,projection),path,acknowledge_revision=True)
    changes={n:{} for n in ('Cumulative %','Period %','Cumulative Amount','Period Amount','_BWR_Plan')}
    previous=D(0);valid=amount is not None and amount>=0;positive=valid and amount>0
    for col,value in zip('GHI',values):
        delta=value-previous if value is not None and previous is not None else None
        money=value*amount if value is not None and valid else None
        movement=delta*amount if delta is not None and valid else None
        changes['Cumulative %'][col+'9']=('input',value)
        changes['_BWR_Plan'][col+'9']=('cache','Unknown' if value is None else value)
        for name,val in zip(('Cumulative %','Period %','Cumulative Amount','Period Amount'),(value,delta,money,movement)):
            if name!='Cumulative %':changes[name][col+'9']=('cache','Unavailable' if val is None else val)
            group=val if positive else None
            changes[name][col+'8']=('cache','Unavailable' if group is None else group)
            heading=val if (valid and (name.endswith('Amount') or positive)) else None
            changes[name][col+'5']=('cache','Unavailable' if heading is None else heading)
        previous=value
    patch_cells(path,changes)
    return path


@pytest.mark.parametrize('values',[(D(0),D('.5'),D(1)),(None,D('.5'),D(1)),(D(1),D('.4'),D(1)),(D(1),D(1),D(1))])
@pytest.mark.parametrize('shares',[(60,40),(60,),()])
def test_inputs_and_signed_reports(tmp_path,values,shares):
    path=fixture_plan(tmp_path,values,shares=shares);before=digest(path)
    review=AdjustedBOQReportService().review(path);cat=BOQReportCatalog(review);plan=cat.select(['b'])
    assert cat.source_kind=='Adjusted BOQ Payment Plan'
    assert plan.total.values[0]==values
    assert plan.total.values[2]==tuple(None if v is None else v*100 for v in values)
    previous=D(0)
    for i,value in enumerate(values):
        expected=(value-previous)*100 if value is not None and previous is not None else None
        assert plan.total.values[3][i]==expected
        previous=value
    assert digest(path)==before
    assert cat.entries['b'].periods[0].mapping_coverage==sum(map(D,shares))/100


@pytest.mark.parametrize('amount',[D(0),None,D(-100)])
def test_signed_boq_amount_limitation_unchanged(tmp_path,amount):
    path=fixture_plan(tmp_path,amount=amount)
    plan=BOQReportCatalog(AdjustedBOQReportService().review(path)).select(['b'])
    assert plan.details[0].row.values[0][0]==1
    assert plan.details[0].row.values[2][0]==(0 if amount==0 else None)
    assert plan.total.values[0][0] is None


@pytest.mark.parametrize('value',['text',True,D('1.01'),D('-.1')])
def test_invalid_cumulative_entries(tmp_path,value):
    path=fixture_plan(tmp_path);patch_cells(path,{'Cumulative %':{'G9':('input',value)}})
    with pytest.raises(ValueError,match='Invalid cumulative input'):AdjustedBOQReportService().review(path)


@pytest.mark.parametrize('change,pattern',[
    ({'Cumulative %':{'G9':('input',D('.3'))}},'saved calculation'),
    ({'Period Amount':{'H9':('cache',None)}},'saved calculation'),
    ({'Period Amount':{'H9':('cache','#VALUE!')}},'saved calculation'),
    ({'Period Amount':{'H9':('formula','=0')}},'Changed calculation formula'),
    ({'_BWR_Plan':{'G9':('cache',D('.2'))}},'normalized saved input'),
    ({'_BWR_Plan':{'A9':('input','changed-key')}},'identity'),
    ({'Cumulative %':{'E9':('input',D(200))}},'Frozen BOQ reference'),
    ({'Cumulative %':{'G6':('input','P99')}},'period identity'),
    ({'_BWR_Plan':{'A1':('input','unsupported-schema')}},'version'),
])
def test_incompatible_or_stale_saved_values_fail_closed(tmp_path,change,pattern):
    path=fixture_plan(tmp_path);patch_cells(path,change)
    with pytest.raises(ValueError,match=pattern):AdjustedBOQReportService().review(path)


def test_formula_input_and_raw_export_without_cache_rejected(tmp_path):
    path=fixture_plan(tmp_path);patch_cells(path,{'Cumulative %':{'G9':('formula','=1')}})
    with pytest.raises(ValueError,match='Invalid cumulative input'):AdjustedBOQReportService().review(path)
    raw=tmp_path/'raw.xlsx';BOQPaymentExportService().export(reviewed(tmp_path),raw,acknowledge_revision=True)
    with pytest.raises(ValueError,match='saved calculation'):AdjustedBOQReportService().review(raw)


def test_word_documents_source_selection_and_export_safety(tmp_path):
    path=fixture_plan(tmp_path);review=AdjustedBOQReportService().review(path);cat=BOQReportCatalog(review)
    plan=cat.select(['b']);before=digest(path)
    folder=export_boq_reports(plan,tmp_path,'adjusted')
    for p in folder.iterdir():
        doc=Document(p);texts='\n'.join(x.text for x in doc.paragraphs)
        assert 'Adjusted BOQ Payment Plan' in texts and 'Adjusted Plan' in texts
        assert 'ADJUSTED_' in p.name
        for i,t in enumerate(doc.tables[1:]):
            page=plan.page(i,'CUMULATIVE' in p.name)
            assert [tuple(c.text for c in r.cells) for r in t.rows[1:]]==list(page.details+page.totals)
    assert digest(path)==before
    cat.save(tmp_path/'selection.json',{'b'})
    assert json.loads((tmp_path/'selection.json').read_text())['schema']=='boq-adjusted-word-selection-v1'
    assert cat.restore(tmp_path/'selection.json')=={'b'}
    with pytest.raises((ValueError,FileExistsError)):export_boq_reports(plan,tmp_path,'adjusted')
    with pytest.raises(ExportCancelled):export_boq_reports(plan,tmp_path,'cancel',cancelled=lambda:True)
    patch_cells(path,{'Cumulative %':{'G9':('input',0)}})
    with pytest.raises(ValueError,match='changed'):export_boq_reports(plan,tmp_path,'stale')


def test_actual_spreadsheet_recalculation(tmp_path):
    engine=shutil.which('soffice')
    if not engine:pytest.skip('LibreOffice engineering proof; native Excel is separate')
    path=fixture_plan(tmp_path)
    w=load_workbook(path);w['Cumulative %']['G9']=D('.25');w['Cumulative %']['H9']=D('.1');w.calculation.calcMode='auto';w.save(path);w.close()
    out=tmp_path/'calculated';out.mkdir()
    result=subprocess.run([engine,'-env:UserInstallation='+(tmp_path/'profile').as_uri(),'--headless','--convert-to','xlsx','--outdir',str(out),str(path)],capture_output=True,text=True,timeout=90)
    assert result.returncode==0,result.stderr
    plan=BOQReportCatalog(AdjustedBOQReportService().review(out/path.name)).select(['b'])
    assert plan.total.values[2]==(D(25),D(10),D(100))
    assert plan.total.values[3]==(D(25),D(-15),D(90))


def test_active_rows_preserve_signed_movements_for_both_views(tmp_path):
    # PO decision: nonzero, not positive-only; zero stays known but inactive.
    path=fixture_plan(tmp_path,values=(D(1),D('.4'),D(1)))
    plan=BOQReportCatalog(AdjustedBOQReportService().review(path)).select(['b'])
    for cumulative in (False,True):
        assert len(plan.page(1,cumulative).details)==1
        assert plan.page(1,cumulative).details[0][-1]==('40.00' if cumulative else '-60.00')
    repeated=tmp_path/'repeated';repeated.mkdir()
    path=fixture_plan(repeated,values=(D(1),D(1),D(1)))
    plan=BOQReportCatalog(AdjustedBOQReportService().review(path)).select(['b'])
    assert plan.total.values[3][1]==0
    assert not plan.page(1,False).details and not plan.page(1,True).details


def test_source_modes_have_independent_selection_and_validation(tmp_path):
    path=fixture_plan(tmp_path);cat=BOQReportCatalog(AdjustedBOQReportService().review(path))
    selection=tmp_path/'selected.json';cat.save(selection,{'b'})
    from progress_studio.services.boq_payment_export import ExportReview
    original=BOQReportCatalog(ExportReview(cat.review.projection,cat.review.sources,False))
    with pytest.raises(ValueError):original.restore(selection)
    with pytest.raises(InterruptedError):AdjustedBOQReportService().review(path,cancelled=lambda:True)
    wrong=tmp_path/'broken.xlsx';wrong.write_bytes(b'not a zip')
    with pytest.raises(ValueError,match='Cannot read'):AdjustedBOQReportService().review(wrong)
    with pytest.raises(ValueError,match='xlsx'):AdjustedBOQReportService().review(tmp_path/'old.xls')


def test_source_choice_routing_without_original_fallback(monkeypatch):
    from types import SimpleNamespace
    from progress_studio.presentation.gui import boq_word_dialog as ui
    class Value:
        def __init__(self,value):self.value=value
        def get(self):return self.value
    calls=[]
    def adjusted(path,**kwargs):calls.append(('adjusted',path));raise ValueError('saved calculation')
    def original(*args,**kwargs):calls.append(('original',args));raise ValueError('original')
    monkeypatch.setattr(ui.AdjustedBOQReportService,'review',lambda self,*a,**k:adjusted(*a,**k))
    monkeypatch.setattr(ui.BOQPaymentExportService,'review',lambda self,*a,**k:original(*a,**k))
    fake=SimpleNamespace(future=None,stage=0,paths=[Value('session'),Value('payment'),Value('')],
        source_mode=Value('adjusted'),adjusted_path=Value('adjusted.xlsx'),
        cancel=SimpleNamespace(is_set=lambda:False),run=lambda work,success,label:work())
    with pytest.raises(ValueError,match='saved calculation'):ui.BOQWordDialog.forward(fake)
    assert calls==[('adjusted','adjusted.xlsx')]
    fake.source_mode.value='original'
    with pytest.raises(ValueError,match='original'):ui.BOQWordDialog.forward(fake)
    assert calls[-1]==('original',('session','payment',''))
