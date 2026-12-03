"""BWR-1 editable BOQ plan; immutable BP projection remains original evidence."""
from openpyxl.worksheet.hyperlink import Hyperlink
from decimal import Decimal
from copy import deepcopy
from openpyxl.styles import Protection, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as col
from openpyxl.workbook.defined_name import DefinedName
from progress_studio.domain.boq_payment_report import report_rows
from progress_studio.config.workbook_protection import WORKBOOK_SHEET_PASSWORD

SCHEMA = 'boq-adjusted-plan-v1'
SHEETS = ('Cumulative %', 'Period %', 'Cumulative Amount', 'Period Amount')


def regularize(wb, projection):
    rows = report_rows(projection)
    periods = len(projection.periods)
    end = len(rows) + 7
    templates = (wb['Percentage'], wb['Amount'])
    sheets = []
    for i, name in enumerate(SHEETS):
        ws = wb.copy_worksheet(templates[0 if i < 2 else 1])
        ws.title = name
        ws.freeze_panes = 'G8'
        ws.sheet_view.showGridLines = False
        ws.print_title_rows = '1:7'
        ws.print_title_cols = 'A:F'
        ws.print_area = f'A1:{col(periods+6)}{end}'
        ws.col_breaks = deepcopy(templates[0 if i < 2 else 1].col_breaks)
        ws.data_validations.dataValidation = []
        ws.conditional_formatting._cf_rules.clear()
        for key in list(ws._cells):
            if key[0] > end:
                del ws._cells[key]
        ws['A1'] = 'BOQ Payment Plan — ' + name
        ws['A2'] = 'Independent plan revision — original mapping and projection retained; not certified payment'
        ws['A3'] = 'Plan'
        ws['B3'] = 'Editable cumulative input' if i == 0 else 'Calculated from Cumulative %'
        ws['E3'] = 'Original projection / diagnostics'
        ws['E3'].hyperlink = Hyperlink(ref="E3", location="'Amount'!A1")
        ws['G3'] = None
        ws['A4'] = 'Edit blue leaf cells → F9 → Save. Blank = unknown; 0% = known zero. No automatic carry-forward.'
        ws['A5'] = 'Known adjusted plan — excludes unknown amounts; not mapping completeness'
        ws['F5'] = 'See row status; references are export-time snapshots'
        for dimension in ws.row_dimensions.values():
            dimension.hidden = False
            dimension.collapsed = False
        ws.protection.sheet = True
        ws.protection.password = WORKBOOK_SHEET_PASSWORD
        ws.protection.selectLockedCells = False
        ws.protection.selectUnlockedCells = False
        # Native Excel grouping on protected sheets remains an explicit acceptance gate.
        for cells in ws:
            for cell in cells:
                if cell.__class__.__name__ != 'MergedCell':
                    cell.protection = Protection(locked=True)
        sheets.append(ws)
    for ws in templates:
        ws["A1"] = "ORIGINAL PROJECTION — " + ws.title
        ws["A4"] = "Original export-time projection only; edits to Cumulative % do not change this evidence."
        ws.protection.sheet = True
        ws.protection.password = WORKBOOK_SHEET_PASSWORD
        ws["B3"].protection = Protection(locked=False)
    calc = wb.create_sheet('_BWR_Plan')
    calc.sheet_state = 'hidden'
    calc.protection.sheet = True
    calc.protection.password = WORKBOOK_SHEET_PASSWORD
    calc.append([SCHEMA, 'Frozen identity / Amount; normalized input status'])
    calc.append(['Key', 'Leaf', 'Valid Amount', 'Amount', 'Original Mapping Status'])
    for p, identity in enumerate(projection.periods, 7):
        calc.cell(6,p,identity)
    for i,row in enumerate(rows,8):
        valid = isinstance(row.amount,Decimal) and row.amount.is_finite() and row.amount >= 0
        for c,v in enumerate((row.key, int(not row.group), int(valid), float(row.amount) if valid else 'Invalid Amount', row.status),1):
            cell=calc.cell(i,c,v)
            if isinstance(v,str):cell.data_type='s'
        for ws in sheets:
            ws.cell(i,6,'Original mapping: '+row.status)
        for p in range(periods):
            c=col(p+7); prev=col(p+6)
            x=f"'Cumulative %'!{c}{i}"
            norm=f"'_BWR_Plan'!{c}{i}"
            if not row.group:
                value=row.values[0][p]
                cell=sheets[0].cell(i,p+7)
                cell.value=float(value) if value is not None else None
                cell.number_format='0.0%;[Red]-0.0%;0.0%'
                cell.protection=Protection(locked=False)
                cell.fill=PatternFill('solid',fgColor='DDEBF7')
                calc.cell(i,p+7,f'=IFERROR(IF(ISBLANK({x}),"Unknown",IF(AND(ISNUMBER({x}),NOT(_xlfn.ISFORMULA({x})),{x}>=0,{x}<=1),{x},"Invalid input")),"Invalid input")')
                sheets[2].cell(i,p+7,f'=IF(AND(ISNUMBER({norm}),\'_BWR_Plan\'!$C{i}=1),{norm}*\'_BWR_Plan\'!$D{i},"Unavailable")')
                if p==0:
                    delta=f'IF(ISNUMBER({norm}),{norm},"Unavailable")'
                else:
                    before=f"'_BWR_Plan'!{prev}{i}"
                    delta=f'IF(AND(ISNUMBER({norm}),ISNUMBER({before})),{norm}-{before},"Unavailable")'
                sheets[1].cell(i,p+7,'='+delta)
                y=f"'Period %'!{c}{i}"
                sheets[3].cell(i,p+7,f'=IF(AND(ISNUMBER({y}),\'_BWR_Plan\'!$C{i}=1),{y}*\'_BWR_Plan\'!$D{i},"Unavailable")')
            else:
                calc.cell(i,p+7,'Group')
        if not row.group:
            first,last='G',col(periods+6)
            dv=DataValidation(type='custom',formula1=f'OR(ISBLANK(G{i}),AND(ISNUMBER(G{i}),NOT(_xlfn.ISFORMULA(G{i})),G{i}>=0,G{i}<=1))',allow_blank=True)
            dv.errorTitle='Enter a cumulative percentage';dv.error='Enter a number from 0% to 100%, or clear for unknown.'
            dv.showErrorMessage=True;dv.errorStyle='stop'
            sheets[0].add_data_validation(dv);dv.add(f'G{i}:{last}{i}')
            status=f'=IF(COUNTIF(\'_BWR_Plan\'!G{i}:{last}{i},"Invalid input")>0,"Invalid input",IF(COUNTIF(\'_BWR_Plan\'!G{i}:{last}{i},"Unknown")>0,"Incomplete plan", "Complete plan"))&IF(COUNTIF(\'Period %\'!G{i}:{last}{i},"<0")>0,"; Decrease", "")&IF(ISNUMBER({last}{i}),IF({last}{i}<1,"; Final below 100%",""),"; Final unknown")'
            sheets[0].cell(i,6,status)
            sheets[0].conditional_formatting.add(f'G{i}:{last}{i}',FormulaRule(formula=[f'IFERROR(OR(AND(NOT(ISBLANK(G{i})),OR(NOT(ISNUMBER(G{i})),_xlfn.ISFORMULA(G{i}),G{i}<0,G{i}>1)),AND(ISNUMBER(G{i}),ISNUMBER(F{i}),G{i}<F{i})),TRUE)'],fill=PatternFill('solid',fgColor='FFE699')))
    # Each hierarchy formula sums leaf rows only; nested summaries never double count.
    for i,row in enumerate(rows,8):
        if not row.group:continue
        members=[j for j,r in enumerate(rows,8) if not r.group and (row.key=='__project_summary__' or r.wbs.startswith(row.wbs+'.'))]
        if not members:
            for ws in sheets:
                for p in range(periods):ws.cell(i,p+7,'Unavailable')
            continue
        a,b=min(members),max(members)
        leaf=f"'_BWR_Plan'!$B${a}:$B${b}"; amount=f"'_BWR_Plan'!$D${a}:$D${b}";valid=f"'_BWR_Plan'!$C${a}:$C${b}"
        basis=f'SUMIF({leaf},1,{amount})'
        for p in range(periods):
            c=col(p+7)
            for idx in (2,3):
                values=f"'{SHEETS[idx]}'!{c}{a}:{c}{b}"
                gate=f'AND(COUNTIFS({leaf},1,{valid},0)=0,{basis}>0,COUNTIFS({leaf},1,{amount},">0",{values},"Unavailable")=0)'
                sheets[idx].cell(i,p+7,f'=IF({gate},SUMIF({leaf},1,{values}),"Unavailable")')
                ref=f"'{SHEETS[idx]}'!{c}{i}"
                sheets[idx-2].cell(i,p+7,f'=IF(ISNUMBER({ref}),{ref}/{basis},"Unavailable")')
    for idx,ws in enumerate(sheets):
        for p in range(periods):
            c=col(p+7)
            for i in range(8,end+1):
                ws.cell(i,p+7).number_format='0.0%;[Red]-0.0%;0.0%' if idx<2 else '#,##0.00;[Red]-#,##0.00;0.00'
            # Known totals are distinct leaf contributions, never nested totals.
            source=SHEETS[idx if idx>=2 else idx+2]
            values=f"'{source}'!{c}8:{c}{end}"
            leaf=f"'_BWR_Plan'!$B$8:$B${end}"
            total=f'SUMIF({leaf},1,{values})'
            count=f'SUMPRODUCT(({leaf}=1)*ISNUMBER({values}))'
            if idx<2:
                valid=f"'_BWR_Plan'!$C$8:$C${end}";amount=f"'_BWR_Plan'!$D$8:$D${end}"
                basis=f'SUMIF({leaf},1,{amount})'
                ws.cell(5,p+7,f'=IF(AND({count}>0,COUNTIFS({leaf},1,{valid},0)=0,{basis}>0),{total}/{basis},"Unavailable")')
            else:ws.cell(5,p+7,f'=IF({count}>0,{total},"Unavailable")')
    wb.defined_names.add(DefinedName('BWR_Schema',attr_text="'_BWR_Plan'!$A$1"))
    wb.properties.subject=SCHEMA
    wb._sheets=sheets+[s for s in wb.worksheets if s not in sheets]
    apply_presentation(wb, end, periods)
    return wb


def apply_presentation(wb, end, periods):
    """Option B changes only formats, conditional formats and tab visibility."""
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.styles.numbers import NumberFormat

    for name in ('Percentage', 'Amount', 'Payment Input', 'Payment'):
        if name in wb:
            wb[name].sheet_state = 'veryHidden'
    for name in SHEETS[1:]:
        ws = wb[name]
        fmt = '0.0%;[Red]-0.0%;""' if name == 'Period %' else '#,##0.00;[Red]-#,##0.00;""'
        for r in (5, *range(8, end + 1)):
            for c in range(7, 7 + periods):
                ws.cell(r, c).number_format = fmt
    ws = wb['Cumulative Amount']
    for p in range(1, periods):
        current, previous = col(p + 7), col(p + 6)
        # Exact numeric completion, never display-rounded equality or unchanged
        # non-completion. Positive basis excludes zero-value completion claims.
        formula = (f'AND(ISNUMBER({current}8),ISNUMBER({previous}8),'
                   f'ISNUMBER($E8),$E8>0,{current}8=$E8,{previous}8=$E8)')
        rule = FormulaRule(formula=[formula])
        rule.dxf = DifferentialStyle(numFmt=NumberFormat(numFmtId=164, formatCode=';;;'))
        ws.conditional_formatting.add(f'{current}8:{current}{end}', rule)
        # A known-contribution headline alone cannot establish full completion.
        headline = (f'AND(ISNUMBER({current}5),ISNUMBER({previous}5),'
                    f'ISNUMBER($E$8),$E$8>0,{current}$8=$E$8,{previous}$8=$E$8,'
                    f'{current}5=$E$8,{previous}5=$E$8)')
        rule = FormulaRule(formula=[headline])
        rule.dxf = DifferentialStyle(numFmt=NumberFormat(numFmtId=164, formatCode=';;;'))
        ws.conditional_formatting.add(f'{current}5', rule)
