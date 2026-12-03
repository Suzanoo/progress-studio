"""Read-only BWR-1 compatibility and independent saved-cache consistency check."""
from datetime import date, datetime
from decimal import Decimal
import re
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import range_boundaries, get_column_letter
from progress_studio.domain.boq_payment_projection import (
    CatalogRow, Diagnostic, ItemProjection, PeriodSource, Projection, number, TOLERANCE,
)
from progress_studio.domain.adjusted_boq_plan import AdjustedItem, adjusted_periods
from progress_studio.domain.boq_payment_report import (
    report_rows, known_projected_totals, known_projected_percentages,
)
from progress_studio.infrastructure.excel.boq_editable_plan import SCHEMA, SHEETS, regularize

RECALCULATE = 'Recalculate with F9 (full calculation if needed), save and close Excel, then select the saved workbook again.'
REEXPORT = 'Use a compatible BWR-1 export with its reference/formula structure intact; preserve this file and re-export separately if necessary.'


def formula_tokens(formula):
    """Accept Excel/LibreOffice lexical rewrites, not a different calculation."""
    if not isinstance(formula, str) or not formula.startswith('='):
        return None
    result = []
    try:
        for token in Tokenizer(formula).items:
            if token.type == 'WHITE-SPACE':
                continue
            value = token.value
            if token.subtype == 'RANGE':
                if '!' in value:
                    sheet, address = value.rsplit('!', 1)
                    value = sheet.strip("'").replace("''", "'") + '!' + address
                value = value.replace('$', '').upper()
                value = re.sub(r'\b([A-Z]+[0-9]+):\1\b', r'\1', value)
            elif token.subtype != 'TEXT':
                value = value.upper().replace('_XLFN.', '').replace('_XLWS.', '')
            result.append((token.type, token.subtype, value))
    except Exception:
        return None
    return tuple(result)


def numeric(value):
    if not isinstance(value, (int, float, Decimal)) or isinstance(value, bool):
        return None
    try:
        return number(value)
    except ValueError:
        return None


def matches(actual, expected, *, percent=False):
    if expected is None:
        return actual == 'Unavailable'
    value = numeric(actual)
    if value is None:
        return False
    # Excel's binary floats and Decimal may differ; never round to displayed cents.
    tolerance = max(Decimal('1e-12') if percent else Decimal('1e-7'), abs(expected)*Decimal('1e-12'))
    return abs(value-expected) <= tolerance


def read_adjusted(path, cancelled=lambda: False):
    def check():
        if cancelled():
            raise InterruptedError('Adjusted report review cancelled')
    check()
    with ZipFile(path) as z:
        for name in z.namelist():
            low=name.lower()
            if 'vbaproject' in low or 'externallinks' in low or 'activex' in low:
                raise ValueError('Unsupported external or macro dependency. '+REEXPORT)
            if name.endswith('.rels'):
                if any(r.attrib.get('TargetMode')=='External' for r in ET.fromstring(z.read(name))):
                    raise ValueError('External workbook relationships are unsupported. '+REEXPORT)
    formulas=load_workbook(path,read_only=True,data_only=False,keep_links=False)
    cached=load_workbook(path,read_only=True,data_only=True,keep_links=False)
    try:
        required=(*SHEETS,'Percentage','Amount','Payment Input','Payment','BOQ Mapping','Activity Mapping','_BP_Data','_BWR_Plan')
        if not set(required)<=set(formulas.sheetnames):
            raise ValueError('This is not a compatible BWR-1 adjusted BOQ workbook. '+REEXPORT)
        names=formulas.defined_names
        if 'BWR_Schema' not in names or list(names['BWR_Schema'].destinations)!=[('_BWR_Plan','$A$1')]:
            raise ValueError('Missing or incompatible adjusted-plan schema. '+REEXPORT)
        # Materialize bounded value/type tables once, avoiding repeated streaming scans.
        tables={}; types={}
        for name in (*SHEETS,'Percentage','Amount','_BP_Data','_BWR_Plan'):
            check();sheet=formulas[name]
            tables[name]={};types[name]={}
            for row in sheet:
                check()
                for cell in row:
                    if cell.value is not None:
                        tables[name][cell.coordinate]=cell.value
                        types[name][cell.coordinate]=cell.data_type
        if any(kind=='f' for kind in types['_BP_Data'].values()):
            raise ValueError('Original projection data contains live formulas. '+REEXPORT)
        get=lambda name,r,c:tables[name].get(f'{get_column_letter(c)}{r}')
        if get('_BWR_Plan',1,1)!=SCHEMA:
            raise ValueError('Unsupported adjusted-plan version. '+REEXPORT)
        def named(name):
            if name not in names:
                raise ValueError('Missing reference '+name+'. '+REEXPORT)
            destinations=list(names[name].destinations)
            if len(destinations)!=1 or destinations[0][0]!='_BP_Data':
                raise ValueError('Invalid reference '+name+'. '+REEXPORT)
            c1,r1,c2,r2=range_boundaries(destinations[0][1])
            if not all(isinstance(v,int) for v in (c1,r1,c2,r2)) or r2>formulas['_BP_Data'].max_row or c2>formulas['_BP_Data'].max_column:
                raise ValueError('Invalid bounded reference '+name+'. '+REEXPORT)
            return [tuple(get('_BP_Data',r,c) for c in range(c1,c2+1)) for r in range(r1,r2+1)]
        periods=tuple(row[0] for row in named('BP_Periods'))
        if not periods or len(set(periods))!=len(periods) or any(not isinstance(p,str) or not p for p in periods):
            raise ValueError('Missing/duplicate payment period identity. '+REEXPORT)
        count=len(periods);end=formulas['_BWR_Plan'].max_row
        if end<8:
            raise ValueError('No adjusted BOQ rows. '+REEXPORT)
        for name in (*SHEETS,'Percentage','Amount','_BWR_Plan'):
            if tuple(get(name,6,c) for c in range(7,7+count))!=periods:
                raise ValueError('Payment period identity/order differs in '+name+'. '+REEXPORT)
            if any(get(name,6,c) is not None for c in range(7+count,formulas[name].max_column+1)):
                raise ValueError('Unexpected payment period columns in '+name+'. '+REEXPORT)
        sources=[]
        for p,identity in enumerate(periods,7):
            when=get('Percentage',7,p)
            if isinstance(when,datetime):when=when.date()
            if when is not None and not isinstance(when,date):
                raise ValueError('Invalid payment date. '+REEXPORT)
            for name in (*SHEETS,'Amount'):
                other=get(name,7,p)
                if isinstance(other,datetime):other=other.date()
                if other!=when:raise ValueError('Payment date reference differs in '+name+'. '+REEXPORT)
            sources.append(PeriodSource(identity,p,when))
        named('BP_Items')  # Validate the bounded original identity index.
        # BP_Items names only the label column; stable keys occupy the adjacent column.
        sheet,area=next(names['BP_Items'].destinations);c1,r1,c2,r2=range_boundaries(area)
        leaf_keys=tuple(get('_BP_Data',r,2) for r in range(r1,r2+1))
        if len(set(leaf_keys))!=len(leaf_keys) or any(not isinstance(k,str) for k in leaf_keys):
            raise ValueError('Duplicate/missing original BOQ identity. '+REEXPORT)
        coverage={k:Decimal(0) for k in leaf_keys};pairs=set()
        for record in named('BP_Relationships'):
            if len(record)!=6:raise ValueError('Invalid Mapping reference width. '+REEXPORT)
            if record[0]=='No saved Mapping' and not record[2]:continue
            key,_,activity,_,share,_=record
            share=numeric(share)
            if key not in coverage or not activity or share is None or not 0<share<=1 or (key,activity) in pairs:
                raise ValueError('Invalid original Mapping trace. '+REEXPORT)
            coverage[key]+=share;pairs.add((key,activity))
        if any(v>1+TOLERANCE for v in coverage.values()):
            raise ValueError('Overallocated original Mapping trace. '+REEXPORT)
        entries=[];keys=[];ordered_leaves=[];diagnostics=[];row_keys=[]
        for r in range(8,end+1):
            check();key=get('_BWR_Plan',r,1);leaf=get('_BWR_Plan',r,2)
            if not isinstance(key,str) or not key or key in keys or isinstance(leaf,bool) or leaf not in (0,1):
                raise ValueError(f'Invalid/duplicate BOQ identity at row {r}. '+REEXPORT)
            keys.append(key);row_keys.append(key)
            for name in (*SHEETS,'Amount'):
                for c in range(1,6):
                    if get(name,r,c)!=get('Percentage',r,c) or types[name].get(f'{get_column_letter(c)}{r}')=='f':
                        raise ValueError(f'Frozen BOQ reference differs at {name}!{get_column_letter(c)}{r}. '+REEXPORT)
            wbs,description,unit,qty,raw=(get('Percentage',r,c) for c in range(1,6))
            if any(types['Percentage'].get(f'{get_column_letter(c)}{r}')=='f' for c in range(1,6)):
                raise ValueError('Frozen BOQ references must be literal values. '+REEXPORT)
            amount=numeric(raw);valid=amount is not None and amount>=0
            if get('_BWR_Plan',r,3)!=int(valid) or (not valid and get('_BWR_Plan',r,4)!='Invalid Amount') or (valid and not matches(get('_BWR_Plan',r,4),amount)):
                raise ValueError(f'Frozen BOQ Amount mismatch at row {r}. '+REEXPORT)
            if not isinstance(description,str) or not description:
                raise ValueError(f'Missing BOQ description at row {r}. '+REEXPORT)
            if any(types['_BWR_Plan'].get(f'{get_column_letter(c)}{r}')=='f' for c in range(1,6)):
                raise ValueError(f'Frozen plan reference contains a formula at row {r}. '+REEXPORT)
            mapping_status=get('_BWR_Plan',r,5)
            if not isinstance(mapping_status,str) or not mapping_status:
                raise ValueError(f'Missing original mapping status at row {r}. '+REEXPORT)
            if mapping_status!=get('Percentage',r,6):
                raise ValueError(f'Original mapping status differs at row {r}. '+REEXPORT)
            item=CatalogRow(key,key,'Cumulative %',r,r,str(wbs or ''),(),description,unit,qty,raw,amount,
                            'Valid' if valid else 'Invalid Amount','item' if leaf else 'group')
            if key=='__project_summary__':
                if r!=8 or leaf:raise ValueError('Invalid project-summary identity. '+REEXPORT)
                continue
            if not leaf:
                entries.append(ItemProjection(item,()));continue
            ordered_leaves.append(key);values=[]
            for c in range(7,7+count):
                raw_input=get('Cumulative %',r,c)
                value=numeric(raw_input)
                if raw_input is not None and (types['Cumulative %'].get(f'{get_column_letter(c)}{r}')=='f' or value is None or not 0<=value<=1):
                    raise ValueError(f'Invalid cumulative input at Cumulative %!{get_column_letter(c)}{r}. Enter a numeric 0–100% or clear for unknown; then '+RECALCULATE)
                values.append(value)
            if key not in coverage:raise ValueError('Unknown original BOQ identity '+key+'. '+REEXPORT)
            states=adjusted_periods(values,periods,amount,coverage[key],str(mapping_status))
            entries.append(AdjustedItem(item,states))
            if any(x.warnings for x in states):diagnostics.append(Diagnostic('AdjustedDecrease',key,'Signed period corrections retained in totals.'))
            if values[-1] is None or values[-1]<1:diagnostics.append(Diagnostic('AdjustedFinal',key,'Final requirement unknown or below 100%; not normalized.'))
            if not valid:diagnostics.append(Diagnostic('InvalidAmount',key,'Money unavailable; signed BOQ Amount support is unchanged.'))
        if tuple(ordered_leaves)!=leaf_keys:
            raise ValueError('BOQ identity/order differs from original projection. '+REEXPORT)
        projection=Projection('bwr2-adjusted-plan-v1',periods,tuple(entries),tuple(diagnostics),
            (('Report source','Adjusted BOQ Payment Plan'),('Workbook schema',SCHEMA),
             ('Original trace','Immutable _BP_Data and original projection retained in reviewed workbook')),
             tuple(sources))
        rows=report_rows(projection)
        if tuple(x.key for x in rows)!=tuple(row_keys):
            raise ValueError('BOQ hierarchy no longer matches its original identity rows. '+REEXPORT)
        # Regenerate only the schema's formula templates, never write/rebuild input.
        expected=Workbook();expected.active.title='Percentage';expected.create_sheet('Amount')
        regularize(expected,projection)
        try:
            cache_tables={}
            for name in (*SHEETS,'_BWR_Plan'):
                check();cache_tables[name]={c.coordinate:c.value for row in cached[name] for c in row if c.value is not None}
            known=known_projected_totals(projection);percentages=known_projected_percentages(projection,known)
            headlines=(percentages.cumulative,percentages.period,known.cumulative,known.period)
            for index,name in enumerate(SHEETS):
                for r,row in enumerate(rows,8):
                    for p in range(count):
                        coordinate=f'{get_column_letter(7+p)}{r}'
                        exp=expected[name][coordinate]
                        if exp.data_type=='f' and formula_tokens(tables[name].get(coordinate))!=formula_tokens(exp.value):
                            raise ValueError(f'Changed calculation formula at {name}!{coordinate}. '+REEXPORT)
                        if name=='Cumulative %' and not row.group:continue
                        if not matches(cache_tables[name].get(coordinate),row.values[index][p],percent=index<2):
                            raise ValueError(f'Missing, invalid or inconsistent saved calculation at {name}!{coordinate}. '+RECALCULATE)
                for p,value in enumerate(headlines[index]):
                    coordinate=f'{get_column_letter(7+p)}5'
                    if formula_tokens(tables[name].get(coordinate))!=formula_tokens(expected[name][coordinate].value):
                        raise ValueError(f'Changed total formula at {name}!{coordinate}. '+REEXPORT)
                    if not matches(cache_tables[name].get(coordinate),value,percent=index<2):
                        raise ValueError(f'Inconsistent saved total at {name}!{coordinate}. '+RECALCULATE)
            for r,row in enumerate(rows,8):
                for p in range(count):
                    coordinate=f'{get_column_letter(7+p)}{r}'
                    if not row.group and formula_tokens(tables['_BWR_Plan'].get(coordinate))!=formula_tokens(expected['_BWR_Plan'][coordinate].value):
                        raise ValueError(f'Changed normalized input formula at {coordinate}. '+REEXPORT)
                    if not row.group:
                        value=row.values[0][p]
                        saved=cache_tables['_BWR_Plan'].get(coordinate)
                        if (value is None and saved!='Unknown') or (value is not None and not matches(saved,value,percent=True)):
                            raise ValueError(f'Inconsistent normalized saved input at {coordinate}. '+RECALCULATE)
            for r,row in enumerate(rows,8):
                if row.group and not (row.amount is None and get('Percentage',r,5) is None) and not matches(get('Percentage',r,5),row.amount):
                    raise ValueError(f'Frozen hierarchy Amount does not reconcile at row {r}. '+REEXPORT)
        finally:
            expected.close()
        check()
        return projection
    finally:
        formulas.close();cached.close()
