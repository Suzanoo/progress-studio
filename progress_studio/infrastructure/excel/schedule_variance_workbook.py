"""Excel-owned Earned Schedule helpers shared by Create and Progress Rebuild.

PV-1 reference: Suzanoo/okd 98bb6de, lib/report/earnedSchedule.ts.
Inputs are the complete weekly reporting curve, never monthly chart samples.
Only legacy Excel functions are used; no dynamic arrays or Python KPI caches.
"""
from openpyxl.utils import get_column_letter

SHEET = "_KPI1_ES"


def build_schedule_variance(workbook, rows, columns, *, scale=1, start=None):
    """Return the fourth-card formula. `scale` converts source values to 0..100.

    rows contains source row numbers in chronological reporting order. start is
    an Excel reference/expression or a date value; it is not an assessment date.
    The hidden sheet belongs exclusively to the Dashboard renderer.
    """
    if SHEET in workbook.sheetnames:
        del workbook[SHEET]
    ws = workbook.create_sheet(SHEET)
    ws.sheet_state = "veryHidden"
    ws.append(["Date", "Plan %", "Actual %", "Eligible Actual date", "Invalid Plan",
               "Interpolated ES date", "Exact last index", "Exact first index"])
    for out, source in enumerate(rows, 3):
        for col, role in enumerate(("date", "plan", "actual"), 1):
            ref = f"'progress'!{get_column_letter(columns[role])}{source}"
            factor = 1 if col == 1 else scale
            ws.cell(out, col, f'=IF(ISNUMBER({ref}),{ref}*{factor},"")')
        ws.cell(out, 4, f'=IFERROR(IF(AND(ISNUMBER(A{out}),ISNUMBER(C{out}),A{out}<=Dashboard!$K$5),A{out},0),0)')
        monotone = "" if out == 3 else f',A{out}>A{out-1},B{out}>=B{out-1}-1E-8'
        ws.cell(out, 5, f'=IFERROR(IF(AND(ISNUMBER(A{out}),ISNUMBER(B{out}),B{out}>=0,B{out}<=100.0001{monotone}),0,1),1)')
    last = len(rows) + 2
    ws['M1'] = 'KPI-1 live calculation; Selected Cutoff is assessment date'
    ws['M2'] = 'Actual Data Date'
    ws['N2'] = f'=IF(MAX(D3:D{last})>0,MAX(D3:D{last}),"")'
    ws['M3'] = 'Actual at/before cutoff (%)'
    ws['N3'] = f'=IF(ISNUMBER(N2),SUMIF(D3:D{last},N2,C3:C{last}),"")'
    ws['M4'] = 'Project start (optional zero origin)'
    ws['N4'] = (f'=IF(ISNUMBER({start}),{start},"")' if isinstance(start, str) else start)
    ws['A2'] = '=IF(AND(ISNUMBER(N4),N4<A3),N4,A3)'
    ws['B2'] = '=IF(AND(ISNUMBER(N4),N4<A3),0,B3)'
    for row in range(2, last+1):
        ws.cell(row, 7, f'=IFERROR(IF(AND(ISNUMBER(B{row}),ISNUMBER($N$3),ABS(B{row}-$N$3)<1E-8),ROW(),0),0)')
        ws.cell(row, 8, f'=IF(G{row}>0,G{row},1000000000)')
        if row > 2:
            ws.cell(row, 6, f'=IFERROR(IF(AND(ISNUMBER($N$3),B{row-1}<$N$3,$N$3<B{row}),A{row-1}+($N$3-B{row-1})/(B{row}-B{row-1})*(A{row}-A{row-1}),""),"")')
    ws['M5'] = 'Earned Schedule date (full precision)'
    ws['N5'] = (f'=IFERROR(IF(AND({len(rows)}>=2,SUM(E3:E{last})=0,ISNUMBER(Dashboard!$K$5),'
                f'ISNUMBER(N3),N3>=0,N3<=100,N3>=B2,N3<=B{last}),'
                f'IF(MAX(G2:G{last})>0,INDEX(A:A,IF(OR(N3=0,N3>=100-1E-8),MIN(H2:H{last}),MAX(G2:G{last}))),'
                f'IF(COUNT(F3:F{last})=1,SUM(F3:F{last}),"")),""),"")')
    ws['M6'] = 'SV(t), full precision calendar days'
    ws['N6'] = '=IF(ISNUMBER(N5),N5-Dashboard!$K$5,"")'
    ws['N6'].number_format = '0.0000000000'
    return f'=IF(ISNUMBER({SHEET}!N6),TEXT(ROUNDUP({SHEET}!N6,0),"+0;-0;0")&" days","Unavailable")'
