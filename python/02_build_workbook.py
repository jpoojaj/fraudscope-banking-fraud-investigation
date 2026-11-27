"""FraudScope - Step 2: build the Excel investigation workbook from results.pkl (formula-driven)."""
import pickle, sys, numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, IconSetRule, CellIsRule, FormulaRule
from openpyxl.chart import BarChart, LineChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment

W = '/home/claude/fraudscope/work'; SRC = '/home/claude/data/PS_20174392719_1491204439457_log.csv'
OUT = sys.argv[1] if len(sys.argv) > 1 else '/mnt/user-data/outputs/FraudScope_Investigation_Workbook.xlsx'
R = pickle.load(open(f'{W}/results.pkl', 'rb'))

# ---------- full-data tier performance with DEFAULT weights ----------
WT = dict(base=10, drain=50, dest=20, night=15, m1=10, k200=5); TH = dict(crit=80, high=60, med=40)
num = dict(step='int16', type='category', amount='float64', oldbalanceOrg='float64', newbalanceOrig='float64',
           oldbalanceDest='float64', isFraud='int8')
d = pd.read_csv(SRC, usecols=list(num), dtype=num); d = d[d.type.isin(['TRANSFER', 'CASH_OUT'])]
drain = (d.oldbalanceOrg > 0) & (d.newbalanceOrig == 0) & ((d.oldbalanceOrg - d.amount).abs() < .01)
sc = WT['base'] + drain * WT['drain'] + (d.oldbalanceDest == 0) * WT['dest'] + (((d.step - 1) % 24) <= 7) * WT['night'] \
     + (d.amount >= 1e6) * WT['m1'] + ((d.amount >= 2e5) & (d.amount < 1e6)) * WT['k200']
tier = np.where(sc >= TH['crit'], 'Critical', np.where(sc >= TH['high'], 'High', np.where(sc >= TH['med'], 'Medium', 'Low')))
d['tier'] = tier; d['fa'] = d.amount * d.isFraud
TIER = d.groupby('tier').agg(n=('isFraud', 'size'), f=('isFraud', 'sum'), fa=('fa', 'sum')).reindex(['Critical', 'High', 'Medium', 'Low']).fillna(0)
print(TIER); del d

# ---------- styles ----------
NAVY, TEAL, RED, AMB, LG, MID = '1F3864', '0F7B8A', 'C0392B', 'E67E22', 'F2F5FA', 'D6DCE5'
F = lambda **k: Font(name='Arial', size=k.pop('size', 10), **k)
fill = lambda c: PatternFill('solid', start_color=c, end_color=c)
thin = Side(style='thin', color='BFC7D5'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
wb = Workbook()

def title(ws, text, sub=None, width=14):
    ws.sheet_view.showGridLines = False
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    c = ws.cell(1, 1, text); c.font = F(size=16, bold=True, color='FFFFFF'); c.fill = fill(NAVY); c.alignment = Alignment(vertical='center', indent=1)
    ws.row_dimensions[1].height = 34
    for i in range(2, width + 1): ws.cell(1, i).fill = fill(NAVY)
    if sub:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width)
        c = ws.cell(2, 1, sub); c.font = F(italic=True, color='555555'); c.alignment = Alignment(indent=1, wrap_text=True, vertical='center'); ws.row_dimensions[2].height = 30

def hdr(ws, row, col, labels, color=NAVY):
    for i, t in enumerate(labels):
        c = ws.cell(row, col + i, t); c.font = F(bold=True, color='FFFFFF'); c.fill = fill(color)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.border = BOX
    ws.row_dimensions[row].height = 32

def put(ws, row, col, v, fmt=None, bold=False, color='000000', bg=None, align=None, border=True):
    c = ws.cell(row, col, v); c.font = F(bold=bold, color=color)
    if fmt: c.number_format = fmt
    if bg: c.fill = fill(bg)
    if border: c.border = BOX
    if align: c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    return c

def section(ws, row, col, text, span=6):
    c = ws.cell(row, col, text); c.font = F(bold=True, size=12, color=TEAL)
    for i in range(col, col + span): ws.cell(row, i).border = Border(bottom=Side(style='medium', color=TEAL))

def name(n, ref): wb.defined_names[n] = DefinedName(n, attr_text=ref)
def widths(ws, ws_w):
    for k, v in ws_w.items(): ws.column_dimensions[k].width = v
INT, PCT2, PCT1, MONEY, DEC = '#,##0;(#,##0);-', '0.00%', '0.0%', '#,##0;(#,##0);-', '#,##0.00'
BLUE = '0000FF'

# =====================================================================  sheet creation order
ws_readme = wb.active; ws_readme.title = 'README'
ws_dash = wb.create_sheet('Dashboard'); ws_type = wb.create_sheet('Txn_Type'); ws_time = wb.create_sheet('Time_Analysis')
ws_amt = wb.create_sheet('Amount_Analysis'); ws_pat = wb.create_sheet('Patterns'); ws_exp = wb.create_sheet('Exposure')
ws_risk = wb.create_sheet('Risk_Model'); ws_q = wb.create_sheet('Alert_Queue'); ws_rec = wb.create_sheet('Recommendations')
ws_data = wb.create_sheet('Txn_Data'); ws_cube = wb.create_sheet('Cube_Data')

# =====================================================================  Cube_Data
cube = R['cube'].sort_values(['type', 'day', 'hour']).reset_index(drop=True)
hdrs = ['Type', 'Day', 'Hour', 'Txns', 'Fraud', 'Amount', 'FraudAmount', 'Flagged']
for j, h in enumerate(hdrs, 1): ws_cube.cell(1, j, h)
for i, r in enumerate(cube.itertuples(index=False), 2):
    for j, v in enumerate([r.type, int(r.day), int(r.hour), int(r.txns), int(r.fraud), float(r.amount), float(r.fraud_amount), int(r.flagged)], 1):
        ws_cube.cell(i, j, v)
CN = len(cube) + 1
tab = Table(displayName='tblCube', ref=f'A1:H{CN}'); tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True); ws_cube.add_table(tab)
ws_cube.freeze_panes = 'A2'; widths(ws_cube, {'A': 12, 'B': 7, 'C': 7, 'D': 12, 'E': 9, 'F': 18, 'G': 18, 'H': 9})
for col, fmt in zip('DEFGH', [INT, INT, MONEY, MONEY, INT]):
    for r in range(2, CN + 1): ws_cube[f'{col}{r}'].number_format = fmt
for nm, col in dict(cb_Type='A', cb_Day='B', cb_Hour='C', cb_Txns='D', cb_Fraud='E', cb_Amt='F', cb_FAmt='G', cb_Flag='H').items():
    name(nm, f"Cube_Data!${col}$2:${col}${CN}")
for row in ws_cube.iter_rows(min_row=1, max_row=CN):
    for c in row: c.font = F(bold=(c.row == 1))

# =====================================================================  Dashboard selectors (needed by others)
title(ws_dash, 'FRAUDSCOPE  |  Banking Fraud Investigation Dashboard', 'PaySim mobile-money simulation · 6,362,620 transactions · 31 days (744 hourly steps) · amounts in simulated currency units', 19)
name('Sel_Type', 'Dashboard!$E$10'); name('Sel_D1', 'Dashboard!$I$10'); name('Sel_D2', 'Dashboard!$M$10'); name('Sel_TypeCrit', 'Dashboard!$Q$10')

# =====================================================================  Txn_Type
title(ws_type, 'Transaction Type Analysis', 'Which transaction types carry the highest fraud rate?  All figures use SUMIFS over the full 6.36M-row cube (Cube_Data).', 12)
hdr(ws_type, 4, 1, ['Type', 'Transactions', '% of txns', 'Fraud txns', 'Fraud rate', 'Total amount', 'Fraud amount', 'Avg fraud ticket', '% of fraud value', 'Flagged by bank rule', 'Rule recall', 'Verdict'])
types = ['CASH_IN', 'CASH_OUT', 'DEBIT', 'PAYMENT', 'TRANSFER']
for i, t in enumerate(types):
    r = 5 + i
    put(ws_type, r, 1, t, bold=True)
    put(ws_type, r, 2, f'=SUMIFS(cb_Txns,cb_Type,$A{r})', INT)
    put(ws_type, r, 3, f'=B{r}/$B$10', PCT1)
    put(ws_type, r, 4, f'=SUMIFS(cb_Fraud,cb_Type,$A{r})', INT)
    put(ws_type, r, 5, f'=IF(B{r}=0,0,D{r}/B{r})', PCT2)
    put(ws_type, r, 6, f'=SUMIFS(cb_Amt,cb_Type,$A{r})', MONEY)
    put(ws_type, r, 7, f'=SUMIFS(cb_FAmt,cb_Type,$A{r})', MONEY)
    put(ws_type, r, 8, f'=IF(D{r}=0,0,G{r}/D{r})', MONEY)
    put(ws_type, r, 9, f'=IF($G$10=0,0,G{r}/$G$10)', PCT1)
    put(ws_type, r, 10, f'=SUMIFS(cb_Flag,cb_Type,$A{r})', INT)
    put(ws_type, r, 11, f'=IF(D{r}=0,0,J{r}/D{r})', PCT2)
    put(ws_type, r, 12, f'=IF(E{r}>=0.005,"HIGH RISK",IF(D{r}>0,"WATCH","NO FRAUD SEEN"))', align='center', bold=True)
put(ws_type, 10, 1, 'TOTAL', bold=True, bg=MID)
for c, f in zip(range(2, 12), ['=SUM(B5:B9)', '=SUM(C5:C9)', '=SUM(D5:D9)', '=IF(B10=0,0,D10/B10)', '=SUM(F5:F9)', '=SUM(G5:G9)', '=IF(D10=0,0,G10/D10)', '=SUM(I5:I9)', '=SUM(J5:J9)', '=IF(D10=0,0,J10/D10)']):
    put(ws_type, 10, c, f, [INT, PCT1, INT, PCT2, MONEY, MONEY, MONEY, PCT1, INT, PCT2][c - 2], bold=True, bg=MID)
put(ws_type, 10, 12, '', bg=MID)
ws_type.conditional_formatting.add('E5:E9', DataBarRule(start_type='num', start_value=0, end_type='max', color='C0392B'))
ws_type.conditional_formatting.add('D5:D9', DataBarRule(start_type='num', start_value=0, end_type='max', color='0F7B8A'))
ws_type.conditional_formatting.add('L5:L9', FormulaRule(formula=['$L5="HIGH RISK"'], fill=fill('F5B7B1'), font=Font(name='Arial', bold=True, color='922B21')))
ws_type.conditional_formatting.add('L5:L9', FormulaRule(formula=['$L5="NO FRAUD SEEN"'], fill=fill('D5F5E3'), font=Font(name='Arial', bold=True, color='1E8449')))
section(ws_type, 12, 1, 'Reading the table', 12)
for i, t in enumerate(['Fraud occurs ONLY in TRANSFER and CASH_OUT: the classic "transfer to mule account, then cash out" chain.',
                       'CASH_IN, DEBIT and PAYMENT show zero fraud: apply low-friction controls here to avoid needless customer declines.',
                       'The bank\'s existing isFlaggedFraud rule recalls a tiny share of fraud (see "Rule recall"): it is not fit for purpose.']):
    ws_type.cell(13 + i, 1, '•  ' + t).font = F()
ch = BarChart(); ch.type = 'col'; ch.title = 'Fraud transactions by type'; ch.style = 10
ch.add_data(Reference(ws_type, min_col=4, min_row=4, max_row=9), titles_from_data=True); ch.set_categories(Reference(ws_type, min_col=1, min_row=5, max_row=9))
ch.legend = None; ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False; ch.height = 8; ch.width = 15
ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True
ws_type.add_chart(ch, 'A18')
ch2 = BarChart(); ch2.type = 'col'; ch2.title = 'Fraud value by type (currency units)'; ch2.style = 12
ch2.add_data(Reference(ws_type, min_col=7, min_row=4, max_row=9), titles_from_data=True); ch2.set_categories(Reference(ws_type, min_col=1, min_row=5, max_row=9))
ch2.legend = None; ch2.roundedCorners = False; ch2.x_axis.delete = False; ch2.y_axis.delete = False; ch2.height = 8; ch2.width = 15
ws_type.add_chart(ch2, 'G18')
widths(ws_type, {'A': 14, 'B': 15, 'C': 10, 'D': 12, 'E': 11, 'F': 20, 'G': 20, 'H': 17, 'I': 13, 'J': 13, 'K': 11, 'L': 18})
ws_type.freeze_panes = 'B5'

# =====================================================================  Time_Analysis (driven by Dashboard selectors)
title(ws_time, 'Time Analysis: when do fraud attempts spike?', 'Tables respond to the Dashboard selectors (transaction type and day range). Hour = (step-1) mod 24; Day = (step-1) div 24 + 1.', 12)
ws_time['A3'] = '="Scope: type = "&Sel_Type&"  |  days "&Sel_D1&" to "&Sel_D2'; ws_time['A3'].font = F(bold=True, color=TEAL)
hdr(ws_time, 4, 1, ['Hour', 'Transactions', 'Fraud txns', 'Fraud rate', '% of all txns', '% of all fraud', 'Fraud value', 'Risk multiple (vs avg)', 'Alert level'])
crit = 'cb_Type,Sel_TypeCrit,cb_Hour,$A{r},cb_Day,">="&Sel_D1,cb_Day,"<="&Sel_D2'
for h in range(24):
    r = 5 + h
    put(ws_time, r, 1, h, bold=True, align='center')
    put(ws_time, r, 2, f'=SUMIFS(cb_Txns,{crit.format(r=r)})', INT)
    put(ws_time, r, 3, f'=SUMIFS(cb_Fraud,{crit.format(r=r)})', INT)
    put(ws_time, r, 4, f'=IF(B{r}=0,0,C{r}/B{r})', PCT2)
    put(ws_time, r, 5, f'=IF($B$29=0,0,B{r}/$B$29)', PCT1)
    put(ws_time, r, 6, f'=IF($C$29=0,0,C{r}/$C$29)', PCT1)
    put(ws_time, r, 7, f'=SUMIFS(cb_FAmt,{crit.format(r=r)})', MONEY)
    put(ws_time, r, 8, f'=IF($D$29=0,0,D{r}/$D$29)', '0.0"x"')
    put(ws_time, r, 9, f'=IF(H{r}>=5,"CRITICAL",IF(H{r}>=2,"ELEVATED","NORMAL"))', align='center', bold=True)
put(ws_time, 29, 1, 'TOTAL', bold=True, bg=MID)
for c, f, fm in [(2, '=SUM(B5:B28)', INT), (3, '=SUM(C5:C28)', INT), (4, '=IF(B29=0,0,C29/B29)', PCT2), (5, '=SUM(E5:E28)', PCT1), (6, '=SUM(F5:F28)', PCT1), (7, '=SUM(G5:G28)', MONEY)]:
    put(ws_time, 29, c, f, fm, bold=True, bg=MID)
put(ws_time, 29, 8, '', bg=MID); put(ws_time, 29, 9, '', bg=MID)
ws_time.conditional_formatting.add('D5:D28', ColorScaleRule(start_type='min', start_color='FFFFFF', mid_type='percentile', mid_value=60, mid_color='FAD7A0', end_type='max', end_color='E74C3C'))
ws_time.conditional_formatting.add('B5:B28', DataBarRule(start_type='num', start_value=0, end_type='max', color='5B9BD5'))
ws_time.conditional_formatting.add('I5:I28', FormulaRule(formula=['$I5="CRITICAL"'], fill=fill('F5B7B1'), font=Font(name='Arial', bold=True, color='922B21')))
ws_time.conditional_formatting.add('I5:I28', FormulaRule(formula=['$I5="ELEVATED"'], fill=fill('FDEBD0'), font=Font(name='Arial', bold=True, color='B9770E')))
ws_time.conditional_formatting.add('I5:I28', FormulaRule(formula=['$I5="NORMAL"'], fill=fill('D5F5E3'), font=Font(name='Arial', color='1E8449')))
put(ws_time, 31, 1, 'Peak fraud-rate hour', bold=True, border=False); ws_time['D31'] = '=IFERROR(INDEX(A5:A28,MATCH(MAX(D5:D28),D5:D28,0)),"n/a")'
put(ws_time, 32, 1, 'Peak fraud-rate value', bold=True, border=False); ws_time['D32'] = '=MAX(D5:D28)'; ws_time['D32'].number_format = PCT2
put(ws_time, 33, 1, 'Fraud rate 00:00-07:59', bold=True, border=False); ws_time['D33'] = '=IF(SUM(B5:B12)=0,0,SUM(C5:C12)/SUM(B5:B12))'; ws_time['D33'].number_format = PCT2
put(ws_time, 34, 1, 'Fraud rate 08:00-23:59', bold=True, border=False); ws_time['D34'] = '=IF(SUM(B13:B28)=0,0,SUM(C13:C28)/SUM(B13:B28))'; ws_time['D34'].number_format = PCT2
put(ws_time, 35, 1, 'Night vs day multiple', bold=True, border=False); ws_time['D35'] = '=IF(D34=0,0,D33/D34)'; ws_time['D35'].number_format = '0.0"x"'
for r in range(31, 36): ws_time[f'D{r}'].font = F(bold=True, color=RED)
# day table
hdr(ws_time, 4, 11, ['Day', 'Transactions', 'Fraud txns', 'Fraud rate'])
for dd in range(1, 32):
    r = 4 + dd
    put(ws_time, r, 11, dd, bold=True, align='center')
    put(ws_time, r, 12, f'=SUMIFS(cb_Txns,cb_Type,Sel_TypeCrit,cb_Day,$K{r})', INT)
    put(ws_time, r, 13, f'=SUMIFS(cb_Fraud,cb_Type,Sel_TypeCrit,cb_Day,$K{r})', INT)
    put(ws_time, r, 14, f'=IF(L{r}=0,0,M{r}/L{r})', PCT2)
ws_time.conditional_formatting.add('N5:N35', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='F1948A'))
c1 = BarChart(); c1.type = 'col'; c1.title = 'Fraud rate by hour of day'; c1.style = 10
c1.add_data(Reference(ws_time, min_col=4, min_row=4, max_row=28), titles_from_data=True); c1.set_categories(Reference(ws_time, min_col=1, min_row=5, max_row=28))
c1.legend = None; c1.roundedCorners = False; c1.x_axis.delete = False; c1.y_axis.delete = False; c1.y_axis.number_format = '0%'; c1.height = 8; c1.width = 17
c1.x_axis.title = 'Hour of day'; c1.x_axis.title.overlay = False
ws_time.add_chart(c1, 'A38')
c2 = LineChart(); c2.title = 'Share of all transactions vs share of all fraud, by hour'; c2.style = 12
c2.add_data(Reference(ws_time, min_col=5, max_col=6, min_row=4, max_row=28), titles_from_data=True); c2.set_categories(Reference(ws_time, min_col=1, min_row=5, max_row=28))
c2.roundedCorners = False; c2.legend.position = 'b'; c2.legend.overlay = False; c2.x_axis.delete = False; c2.y_axis.delete = False; c2.y_axis.number_format = '0%'; c2.height = 8; c2.width = 17
ws_time.add_chart(c2, 'F38')
c3 = LineChart(); c3.title = 'Daily fraud transactions'; c3.style = 12
c3.add_data(Reference(ws_time, min_col=13, min_row=4, max_row=35), titles_from_data=True); c3.set_categories(Reference(ws_time, min_col=11, min_row=5, max_row=35))
c3.legend = None; c3.roundedCorners = False; c3.x_axis.delete = False; c3.y_axis.delete = False; c3.height = 8; c3.width = 17
ws_time.add_chart(c3, 'K38')
widths(ws_time, {'A': 22, 'B': 14, 'C': 11, 'D': 11, 'E': 12, 'F': 12, 'G': 20, 'H': 14, 'I': 13, 'J': 3, 'K': 7, 'L': 14, 'M': 11, 'N': 11})
ws_time.freeze_panes = 'B5'

# =====================================================================  Amount_Analysis
title(ws_amt, 'Amount Analysis: which transaction sizes look suspicious?', 'Scope: TRANSFER + CASH_OUT (the only types with fraud). Band counts come from the full dataset (static values from Python); ratios are live formulas.', 11)
hdr(ws_amt, 4, 1, ['Amount band', 'TRANSFER + CASH_OUT txns', 'Fraud txns', 'Fraud rate', '% of fraud', 'Cumulative % of fraud', 'Fraud value', 'Risk multiple'])
bands = R['bands']; n0 = len(bands)
for i, b in enumerate(bands.itertuples(index=False)):
    r = 5 + i
    put(ws_amt, r, 1, b.band, bold=True); put(ws_amt, r, 2, int(b.txns), INT, color=BLUE); put(ws_amt, r, 3, int(b.fraud), INT, color=BLUE)
    put(ws_amt, r, 4, f'=IF(B{r}=0,0,C{r}/B{r})', PCT2); put(ws_amt, r, 5, f'=C{r}/$C${5 + n0}', PCT1)
    put(ws_amt, r, 6, f'=SUM($E$5:E{r})', PCT1); put(ws_amt, r, 7, float(b.fraud_amount), MONEY, color=BLUE)
    put(ws_amt, r, 8, f'=IF($D${5 + n0}=0,0,D{r}/$D${5 + n0})', '0.0"x"')
tr = 5 + n0
put(ws_amt, tr, 1, 'TOTAL', bold=True, bg=MID)
put(ws_amt, tr, 2, f'=SUM(B5:B{tr - 1})', INT, bold=True, bg=MID); put(ws_amt, tr, 3, f'=SUM(C5:C{tr - 1})', INT, bold=True, bg=MID)
put(ws_amt, tr, 4, f'=C{tr}/B{tr}', PCT2, bold=True, bg=MID); put(ws_amt, tr, 5, f'=SUM(E5:E{tr - 1})', PCT1, bold=True, bg=MID)
put(ws_amt, tr, 6, '', bg=MID); put(ws_amt, tr, 7, f'=SUM(G5:G{tr - 1})', MONEY, bold=True, bg=MID); put(ws_amt, tr, 8, '', bg=MID)
ws_amt.conditional_formatting.add(f'D5:D{tr - 1}', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='E74C3C'))
ws_amt.conditional_formatting.add(f'C5:C{tr - 1}', DataBarRule(start_type='num', start_value=0, end_type='max', color='C0392B'))
ws_amt.conditional_formatting.add(f'H5:H{tr - 1}', IconSetRule('3Arrows', 'num', [0, 1, 3]))
ws_amt['A' + str(tr + 1)] = 'Blue = values computed in Python from the full dataset (Step 1 script). Black = formulas.'; ws_amt['A' + str(tr + 1)].font = F(italic=True, color='777777')
r0 = tr + 3; section(ws_amt, r0, 1, 'Fraud vs legitimate ticket size (TRANSFER + CASH_OUT)', 9)
hdr(ws_amt, r0 + 1, 1, ['Type', 'Group', 'Count', 'Mean', 'Median', '75th pct', 'Max', 'Mean ratio (fraud / legit)'])
fs = R['fraud_stats'].set_index('type'); ls = R['legit_tc_stats'].set_index('type'); rr = r0 + 2
for t in ['TRANSFER', 'CASH_OUT']:
    for g, S in [('Fraud', fs), ('Legitimate', ls)]:
        put(ws_amt, rr, 1, t, bold=True); put(ws_amt, rr, 2, g)
        for j, k in enumerate(['count', 'mean', '50%', '75%', 'max']): put(ws_amt, rr, 3 + j, float(S.loc[t, k]), INT if j == 0 else MONEY, color=BLUE)
        put(ws_amt, rr, 8, f'=D{rr}/D{rr + 1}' if g == 'Fraud' else '', '0.0"x"'); rr += 1
ws_amt.cell(rr + 1, 1, 'Insight: fraud tickets cluster near the 10,000,000 cap and are several times larger than the typical legitimate ticket; yet most legitimate tickets are small, so a single amount cut-off misses many cases.').font = F(italic=True)
ch = BarChart(); ch.type = 'col'; ch.title = 'Fraud transactions by amount band'; ch.style = 10
ch.add_data(Reference(ws_amt, min_col=3, min_row=4, max_row=tr - 1), titles_from_data=True); ch.set_categories(Reference(ws_amt, min_col=1, min_row=5, max_row=tr - 1))
ch.legend = None; ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False; ch.height = 8; ch.width = 16
ws_amt.add_chart(ch, f'A{rr + 3}')
ch = BarChart(); ch.type = 'col'; ch.title = 'Fraud rate by amount band'; ch.style = 12
ch.add_data(Reference(ws_amt, min_col=4, min_row=4, max_row=tr - 1), titles_from_data=True); ch.set_categories(Reference(ws_amt, min_col=1, min_row=5, max_row=tr - 1))
ch.legend = None; ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False; ch.y_axis.number_format = '0%'; ch.height = 8; ch.width = 16
ws_amt.add_chart(ch, f'F{rr + 3}')
widths(ws_amt, {'A': 16, 'B': 22, 'C': 13, 'D': 14, 'E': 14, 'F': 18, 'G': 20, 'H': 22}); ws_amt.freeze_panes = 'B5'

# =====================================================================  Patterns
title(ws_pat, 'Pattern & Behaviour Analysis: which signals indicate unusual activity?', 'Each row is a candidate rule evaluated on all TRANSFER + CASH_OUT transactions. Lift = how many times more likely than baseline a flagged txn is fraud.', 10)
hdr(ws_pat, 4, 1, ['Candidate signal', 'Txns matching', 'Fraud caught', 'Precision', 'Recall (of all fraud)', 'Lift vs baseline', 'Fraud value caught', '% fraud value caught', 'Alerts per day', 'Assessment'])
put(ws_pat, 5, 1, 'BASELINE: all TRANSFER + CASH_OUT', bold=True, bg=MID)
put(ws_pat, 5, 2, '=Txn_Type!B6+Txn_Type!B9', INT, bg=MID); put(ws_pat, 5, 3, '=Txn_Type!D6+Txn_Type!D9', INT, bg=MID); put(ws_pat, 5, 4, '=C5/B5', PCT2, bg=MID)
put(ws_pat, 5, 5, '=C5/Txn_Type!$D$10', PCT1, bg=MID); put(ws_pat, 5, 6, 1, '0.0"x"', bg=MID); put(ws_pat, 5, 7, '=Txn_Type!G6+Txn_Type!G9', MONEY, bg=MID)
put(ws_pat, 5, 8, '=G5/Txn_Type!$G$10', PCT1, bg=MID); put(ws_pat, 5, 9, '=B5/31', INT, bg=MID); put(ws_pat, 5, 10, 'reference', bg=MID)
pats = list(R['patterns'].items())
for i, (k, (n, f, fa)) in enumerate(pats):
    r = 6 + i
    put(ws_pat, r, 1, k, bold=True); put(ws_pat, r, 2, n, INT, color=BLUE); put(ws_pat, r, 3, f, INT, color=BLUE)
    put(ws_pat, r, 4, f'=IF(B{r}=0,0,C{r}/B{r})', PCT2); put(ws_pat, r, 5, f'=C{r}/Txn_Type!$D$10', PCT1)
    put(ws_pat, r, 6, f'=IF($D$5=0,0,D{r}/$D$5)', '0.0"x"'); put(ws_pat, r, 7, fa, MONEY, color=BLUE); put(ws_pat, r, 8, f'=G{r}/Txn_Type!$G$10', PCT1)
    put(ws_pat, r, 9, f'=B{r}/31', INT)
    put(ws_pat, r, 10, f'=IF(AND(D{r}>=0.5,E{r}>=0.5),"STRONG RULE",IF(D{r}>=0.5,"HIGH PRECISION, LOW REACH",IF(E{r}>=0.5,"BROAD, NOISY","WEAK ALONE")))', bold=True, align='center')
pe = 5 + len(pats)
ws_pat.conditional_formatting.add(f'D6:D{pe}', ColorScaleRule(start_type='num', start_value=0, start_color='FFFFFF', end_type='num', end_value=1, end_color='27AE60'))
ws_pat.conditional_formatting.add(f'E6:E{pe}', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=1, color='5B9BD5'))
ws_pat.conditional_formatting.add(f'F6:F{pe}', IconSetRule('3Arrows', 'num', [0, 2, 20]))
ws_pat.conditional_formatting.add(f'J6:J{pe}', FormulaRule(formula=['$J6="STRONG RULE"'], fill=fill('D5F5E3'), font=Font(name='Arial', bold=True, color='1E8449')))
ws_pat.conditional_formatting.add(f'J6:J{pe}', FormulaRule(formula=['$J6="BROAD, NOISY"'], fill=fill('FDEBD0'), font=Font(name='Arial', bold=True, color='B9770E')))
ws_pat.conditional_formatting.add(f'J6:J{pe}', FormulaRule(formula=['$J6="HIGH PRECISION, LOW REACH"'], fill=fill('D6EAF8'), font=Font(name='Arial', bold=True, color='1F618D')))
m0 = pe + 3; section(ws_pat, m0, 1, 'Existing bank rule (isFlaggedFraud): performance check', 10)
for i, (lab, f, fm) in enumerate([('Transactions flagged by existing rule', '=Txn_Type!J10', INT), ('Total fraud transactions', '=Txn_Type!D10', INT),
                                  ('Existing-rule recall', f'=B{m0 + 1}/B{m0 + 2}', PCT2), ('Fraud transactions MISSED by existing rule', f'=B{m0 + 2}-B{m0 + 1}', INT)]):
    put(ws_pat, m0 + 1 + i, 1, lab, bold=True); put(ws_pat, m0 + 1 + i, 2, f, fm, bold=(i >= 2), color=RED if i >= 2 else '000000')
mm = m0 + 7; section(ws_pat, mm, 1, 'Mule-account indicators (fraud destinations)', 10)
put(ws_pat, mm + 1, 1, 'Fraud transactions', bold=True); put(ws_pat, mm + 1, 2, '=Txn_Type!D10', INT)
put(ws_pat, mm + 2, 1, 'Unique destination accounts receiving fraud', bold=True); put(ws_pat, mm + 2, 2, R['mule_dest_n'], INT, color=BLUE)
put(ws_pat, mm + 3, 1, 'Unique origin accounts defrauded', bold=True); put(ws_pat, mm + 3, 2, R['orig_n'], INT, color=BLUE)
put(ws_pat, mm + 4, 1, 'Avg fraud txns per mule destination', bold=True); put(ws_pat, mm + 4, 2, f'=B{mm + 1}/B{mm + 2}', '0.00')
ws_pat.cell(mm + 6, 1, 'Reading: nearly every mule destination is used once, so a blocklist of known mule accounts would not scale; behavioural rules on the sender side are needed.').font = F(italic=True)
widths(ws_pat, {'A': 50, 'B': 16, 'C': 13, 'D': 12, 'E': 16, 'F': 14, 'G': 20, 'H': 16, 'I': 13, 'J': 28}); ws_pat.freeze_panes = 'B5'

# =====================================================================  Risk_Model
title(ws_risk, 'Fraud-Risk Scoring Model', 'Transparent points-based rule score (editable weights, blue) + gradient-boosting ML score. Weights drive the live scoring in Txn_Data and Alert_Queue.', 10)
section(ws_risk, 4, 1, 'A. Rule weights  (edit the blue cells: scores in Txn_Data recalculate)', 4)
hdr(ws_risk, 5, 1, ['Risk factor', 'Rationale', 'Points', 'Name'])
wrows = [('Base: TRANSFER or CASH_OUT', 'Only these two types contain fraud', WT['base'], 'W_Base'),
         ('Account fully drained', 'New balance = 0 and amount = old balance', WT['drain'], 'W_Drain'),
         ('Destination balance was zero', 'Empty / newly opened mule account', WT['dest'], 'W_Dest'),
         ('Night window 00:00-07:59', 'Fraud flat across hours, legit traffic is not', WT['night'], 'W_Night'),
         ('Amount >= 1,000,000', 'Fraud tickets are very large', WT['m1'], 'W_1M'),
         ('Amount 200,000 - 999,999', 'Elevated ticket size', WT['k200'], 'W_200K')]
dv_w = DataValidation(type='whole', operator='between', formula1='0', formula2='100', showErrorMessage=True, errorTitle='Invalid weight', error='Enter a whole number 0-100.')
ws_risk.add_data_validation(dv_w)
for i, (a, b, c, nm) in enumerate(wrows):
    r = 6 + i; put(ws_risk, r, 1, a, bold=True); put(ws_risk, r, 2, b); put(ws_risk, r, 3, c, '0', color=BLUE, bg='FFF9DB', align='center'); put(ws_risk, r, 4, nm, color='777777')
    name(nm, f'Risk_Model!$C${r}'); dv_w.add(f'C{r}')
section(ws_risk, 13, 1, 'B. Tier thresholds & investigator actions', 6)
hdr(ws_risk, 14, 1, ['Tier', 'Action', 'Min score', 'SLA'])
for i, (t, a, v, nm, sla) in enumerate([('Critical', 'Auto-hold transaction; senior investigator call-back', TH['crit'], 'T_Crit', '< 1 hour'), ('High', 'Hold & step-up authentication; queue for review', TH['high'], 'T_High', '< 4 hours'),
                                        ('Medium', 'Monitor; SMS verification to customer', TH['med'], 'T_Med', '< 24 hours'), ('Low', 'Pass; sample for QA', 0, '', 'n/a')]):
    r = 15 + i; put(ws_risk, r, 1, t, bold=True); put(ws_risk, r, 2, a); put(ws_risk, r, 3, v, '0', color=BLUE if nm else '000000', bg='FFF9DB' if nm else None, align='center'); put(ws_risk, r, 4, sla, align='center')
    if nm: name(nm, f'Risk_Model!$C${r}')
ws_risk.conditional_formatting.add('A15:A18', FormulaRule(formula=['$A15="Critical"'], fill=fill('E74C3C'), font=Font(name='Arial', bold=True, color='FFFFFF')))
ws_risk.conditional_formatting.add('A15:A18', FormulaRule(formula=['$A15="High"'], fill=fill('F39C12'), font=Font(name='Arial', bold=True, color='FFFFFF')))
ws_risk.conditional_formatting.add('A15:A18', FormulaRule(formula=['$A15="Medium"'], fill=fill('F7DC6F'), font=Font(name='Arial', bold=True)))
ws_risk.conditional_formatting.add('A15:A18', FormulaRule(formula=['$A15="Low"'], fill=fill('ABEBC6'), font=Font(name='Arial', bold=True)))
section(ws_risk, 20, 1, 'C. Rule-score performance on the FULL dataset (2,770,409 TRANSFER + CASH_OUT txns, default weights)', 9)
hdr(ws_risk, 21, 1, ['Tier', 'Txns', 'Fraud txns', 'Precision', 'Recall (of all fraud)', 'Fraud value', 'Alerts per day', 'Cumulative recall', 'Cumulative alerts / day'])
for i, t in enumerate(['Critical', 'High', 'Medium', 'Low']):
    r = 22 + i; put(ws_risk, r, 1, t, bold=True); put(ws_risk, r, 2, int(TIER.loc[t, 'n']), INT, color=BLUE); put(ws_risk, r, 3, int(TIER.loc[t, 'f']), INT, color=BLUE)
    put(ws_risk, r, 4, f'=IF(B{r}=0,0,C{r}/B{r})', PCT2); put(ws_risk, r, 5, f'=C{r}/Txn_Type!$D$10', PCT2); put(ws_risk, r, 6, float(TIER.loc[t, 'fa']), MONEY, color=BLUE)
    put(ws_risk, r, 7, f'=B{r}/31', INT); put(ws_risk, r, 8, f'=SUM($E$22:E{r})', PCT2); put(ws_risk, r, 9, f'=SUM($G$22:G{r})', INT)
put(ws_risk, 26, 1, 'TOTAL', bold=True, bg=MID)
for c, f, fm in [(2, '=SUM(B22:B25)', INT), (3, '=SUM(C22:C25)', INT), (4, '=C26/B26', PCT2), (5, '=SUM(E22:E25)', PCT2), (6, '=SUM(F22:F25)', MONEY), (7, '=SUM(G22:G25)', INT)]: put(ws_risk, 26, c, f, fm, bold=True, bg=MID)
put(ws_risk, 26, 8, '', bg=MID); put(ws_risk, 26, 9, '', bg=MID)
ws_risk['A27'] = 'Blue values were computed at the default weights/thresholds above; if you change weights, re-run Step 1/2 scripts for this table. The live scoring in Txn_Data always follows your edits.'; ws_risk['A27'].font = F(italic=True, color='777777')
ws_risk.conditional_formatting.add('E22:E25', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=1, color='27AE60'))
ws_risk.conditional_formatting.add('D22:D25', ColorScaleRule(start_type='num', start_value=0, start_color='FFFFFF', end_type='num', end_value=1, end_color='27AE60'))
section(ws_risk, 29, 1, 'D. Machine-learning model (HistGradientBoosting, 70/30 stratified split, TRANSFER + CASH_OUT)', 9)
for i, (k, v, fm) in enumerate([('ROC-AUC (hold-out)', R['auc'], '0.0000'), ('PR-AUC / average precision (hold-out)', R['pr_auc'], '0.0000'), ('Hold-out transactions', R['test_n'], INT), ('Hold-out fraud cases', R['test_fraud'], INT)]):
    put(ws_risk, 30 + i, 1, k, bold=True); put(ws_risk, 30 + i, 2, v, fm, color=BLUE)
hdr(ws_risk, 35, 1, ['ML score threshold', 'True positives', 'False positives', 'False negatives', 'Precision', 'Recall', 'F1'])
for i, (t, tp, fp, fn, p_, r_) in enumerate(R['thresholds']):
    r = 36 + i; put(ws_risk, r, 1, t, '0.00', bold=True, align='center'); put(ws_risk, r, 2, tp, INT, color=BLUE); put(ws_risk, r, 3, fp, INT, color=BLUE); put(ws_risk, r, 4, fn, INT, color=BLUE)
    put(ws_risk, r, 5, f'=B{r}/(B{r}+C{r})', PCT2); put(ws_risk, r, 6, f'=B{r}/(B{r}+D{r})', PCT2); put(ws_risk, r, 7, f'=2*E{r}*F{r}/(E{r}+F{r})', PCT2)
ws_risk.conditional_formatting.add('G36:G41', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='27AE60'))
hdr(ws_risk, 43, 1, ['Feature (permutation importance, PR-AUC drop)', 'Importance'])
for i, (k, v) in enumerate(R['importance'][:8]): put(ws_risk, 44 + i, 1, k, bold=True); put(ws_risk, 44 + i, 2, max(float(v), 0), '0.0000', color=BLUE)
ws_risk.conditional_formatting.add('B44:B51', DataBarRule(start_type='num', start_value=0, end_type='max', color='0F7B8A'))
ws_risk['A53'] = 'CAUTION: PaySim is synthetic and its fraud is almost perfectly separable (drained accounts). Real-world precision/recall will be materially lower; recalibrate on live data before deployment.'; ws_risk['A53'].font = F(bold=True, color=RED)
dn = DoughnutChart(); dn.title = 'Fraud caught by tier (full data)'; dn.add_data(Reference(ws_risk, min_col=3, min_row=21, max_row=25), titles_from_data=True); dn.set_categories(Reference(ws_risk, min_col=1, min_row=22, max_row=25))
dn.roundedCorners = False; dn.legend.position = 'r'; dn.legend.overlay = False; dn.height = 7.5; dn.width = 12
ws_risk.add_chart(dn, 'F29')
widths(ws_risk, {'A': 44, 'B': 46, 'C': 14, 'D': 20, 'E': 18, 'F': 18, 'G': 14, 'H': 18, 'I': 20})

# =====================================================================  Txn_Data (investigator sample, live scoring)
samp = R['sample']; NR = len(samp) + 1
cols = ['TxnID', 'Step', 'Type', 'Amount', 'NameOrig', 'OldBalOrig', 'NewBalOrig', 'NameDest', 'OldBalDest', 'NewBalDest', 'IsFraud_Actual', 'IsFlagged_BankRule', 'ML_Score',
        'Hour', 'Day', 'Drained', 'DestZero', 'Night', 'Rule_Score', 'Tier', 'Queue_Key']
for j, h in enumerate(cols, 1): ws_data.cell(1, j, h)
S = samp[['TxnID', 'step', 'type', 'amount', 'nameOrig', 'oldbalanceOrg', 'newbalanceOrig', 'nameDest', 'oldbalanceDest', 'newbalanceDest', 'isFraud', 'isFlaggedFraud', 'ml_score']].values.tolist()
for i, row in enumerate(S, 2):
    for j, v in enumerate(row, 1): ws_data.cell(i, j, v)
    ws_data.cell(i, 14, f'=MOD(B{i}-1,24)'); ws_data.cell(i, 15, f'=INT((B{i}-1)/24)+1')
    ws_data.cell(i, 16, f'=IF(AND(F{i}>0,G{i}=0,ABS(F{i}-D{i})<0.01),1,0)'); ws_data.cell(i, 17, f'=IF(I{i}=0,1,0)'); ws_data.cell(i, 18, f'=IF(N{i}<=7,1,0)')
    ws_data.cell(i, 19, f'=IF(OR(C{i}="TRANSFER",C{i}="CASH_OUT"),W_Base+P{i}*W_Drain+Q{i}*W_Dest+R{i}*W_Night+IF(D{i}>=1000000,W_1M,IF(D{i}>=200000,W_200K,0)),0)')
    ws_data.cell(i, 20, f'=IF(S{i}>=T_Crit,"Critical",IF(S{i}>=T_High,"High",IF(S{i}>=T_Med,"Medium","Low")))')
    ws_data.cell(i, 21, f'=S{i}+M{i}+ROW()/10000000')
t = Table(displayName='tblTxn', ref=f'A1:U{NR}'); t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True); ws_data.add_table(t)
for c in range(1, 22):
    ws_data.cell(1, c).font = F(bold=True, color='FFFFFF')
    ws_data.column_dimensions[L(c)].width = 14
ws_data.column_dimensions['D'].width = 16
for col in 'DFGIJ':
    for r in range(2, NR + 1): ws_data[f'{col}{r}'].number_format = MONEY
for r in range(2, NR + 1): ws_data[f'M{r}'].number_format = '0.000'; ws_data[f'U{r}'].number_format = '0.000'
ws_data.freeze_panes = 'D2'
ws_data.conditional_formatting.add(f'T2:T{NR}', FormulaRule(formula=['$T2="Critical"'], fill=fill('E74C3C'), font=Font(name='Arial', color='FFFFFF', bold=True)))
ws_data.conditional_formatting.add(f'T2:T{NR}', FormulaRule(formula=['$T2="High"'], fill=fill('F39C12'), font=Font(name='Arial', color='FFFFFF', bold=True)))
ws_data.conditional_formatting.add(f'T2:T{NR}', FormulaRule(formula=['$T2="Medium"'], fill=fill('F7DC6F')))
ws_data.conditional_formatting.add(f'S2:S{NR}', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=105, color='C0392B'))
ws_data['W1'] = 'Investigator extract: all 8,213 confirmed frauds + 18,000 randomly sampled legitimate txns (case-control sample). Fraud rate here is NOT the true rate (0.13%).'
ws_data['W1'].font = F(italic=True, color=RED)
name('d_ID', f'Txn_Data!$A$2:$A${NR}'); name('d_Type', f'Txn_Data!$C$2:$C${NR}'); name('d_Amt', f'Txn_Data!$D$2:$D${NR}'); name('d_Orig', f'Txn_Data!$E$2:$E${NR}')
name('d_Dest', f'Txn_Data!$H$2:$H${NR}'); name('d_Fraud', f'Txn_Data!$K$2:$K${NR}'); name('d_ML', f'Txn_Data!$M$2:$M${NR}'); name('d_Hour', f'Txn_Data!$N$2:$N${NR}')
name('d_Score', f'Txn_Data!$S$2:$S${NR}'); name('d_Tier', f'Txn_Data!$T$2:$T${NR}'); name('d_Key', f'Txn_Data!$U$2:$U${NR}')

# =====================================================================  Alert_Queue
title(ws_q, 'Investigator Alert Queue: top 50 by composite risk', 'Ranked live by Queue_Key = rule score + ML probability (tie-break by row). Change weights in Risk_Model and the queue re-ranks.', 13)
hdr(ws_q, 4, 1, ['Priority', 'Txn ID', 'Type', 'Amount', 'Origin account', 'Destination account', 'Hour', 'Rule score', 'ML score', 'Tier', 'Action', 'SLA', 'Confirmed fraud?'])
for k in range(1, 51):
    r = 4 + k; put(ws_q, r, 1, k, bold=True, align='center')
    put(ws_q, r, 14, f'=MATCH(LARGE(d_Key,A{r}),d_Key,0)', '0', color='FFFFFF', border=False)
    for c, rng, fm in [(2, 'd_ID', None), (3, 'd_Type', None), (4, 'd_Amt', MONEY), (5, 'd_Orig', None), (6, 'd_Dest', None), (7, 'd_Hour', '00'), (8, 'd_Score', '0'), (9, 'd_ML', '0.000'), (10, 'd_Tier', None)]:
        put(ws_q, r, c, f'=INDEX({rng},$N{r})', fm, align='center' if c in (7, 8, 9, 10) else None)
    put(ws_q, r, 11, f'=IFERROR(INDEX(Risk_Model!$B$15:$B$18,MATCH(J{r},Risk_Model!$A$15:$A$18,0)),"")')
    put(ws_q, r, 12, f'=IFERROR(INDEX(Risk_Model!$D$15:$D$18,MATCH(J{r},Risk_Model!$A$15:$A$18,0)),"")', align='center')
    put(ws_q, r, 13, f'=IF(INDEX(d_Fraud,$N{r})=1,"YES","no")', align='center', bold=True)
ws_q['N4'] = 'row idx'; ws_q['N4'].font = F(color='FFFFFF')
ws_q.conditional_formatting.add('J5:J54', FormulaRule(formula=['$J5="Critical"'], fill=fill('E74C3C'), font=Font(name='Arial', bold=True, color='FFFFFF')))
ws_q.conditional_formatting.add('J5:J54', FormulaRule(formula=['$J5="High"'], fill=fill('F39C12'), font=Font(name='Arial', bold=True, color='FFFFFF')))
ws_q.conditional_formatting.add('M5:M54', FormulaRule(formula=['$M5="YES"'], fill=fill('F5B7B1'), font=Font(name='Arial', bold=True, color='922B21')))
ws_q.conditional_formatting.add('D5:D54', DataBarRule(start_type='num', start_value=0, end_type='max', color='5B9BD5'))
put(ws_q, 56, 1, 'Queue precision (top 50)', bold=True, border=False); ws_q['D56'] = '=COUNTIF(M5:M54,"YES")/50'; ws_q['D56'].number_format = '0.0%'; ws_q['D56'].font = F(bold=True, color=RED)
put(ws_q, 57, 1, 'Value at stake in queue', bold=True, border=False); ws_q['D57'] = '=SUM(D5:D54)'; ws_q['D57'].number_format = MONEY; ws_q['D57'].font = F(bold=True)
ws_q['A58'] = 'Note: Txn_Data over-represents fraud, so queue precision is optimistic; use Risk_Model section C for true full-data precision.'; ws_q['A58'].font = F(italic=True, color='777777')
widths(ws_q, {'A': 9, 'B': 11, 'C': 11, 'D': 16, 'E': 16, 'F': 17, 'G': 7, 'H': 11, 'I': 10, 'J': 10, 'K': 52, 'L': 12, 'M': 16, 'N': 3}); ws_q.freeze_panes = 'C5'

# =====================================================================  Exposure
title(ws_exp, 'Financial Exposure & Business Case', 'Blue cells are assumptions you can change. All amounts in simulated PaySim currency units.', 6)
section(ws_exp, 4, 1, 'A. Observed exposure (full dataset)', 5)
rows = [('Total fraud transactions', '=Txn_Type!D10', INT), ('Gross fraud value (30-day window)', '=Txn_Type!G10', MONEY), ('Average fraud ticket', '=Txn_Type!H10', MONEY),
        ('Fraud as % of total transaction value', '=Txn_Type!G10/Txn_Type!F10', PCT2), ('Fraud rate (by count)', '=Txn_Type!E10', PCT2)]
for i, (a, f, fm) in enumerate(rows): put(ws_exp, 5 + i, 1, a, bold=True); put(ws_exp, 5 + i, 2, f, fm)
section(ws_exp, 11, 1, 'B. Assumptions', 5)
asm = [('Days covered by dataset', 31, '0', 'D_Days', 'PaySim step 744 = 31 days'), ('Share of flagged fraud actually stopped before cash-out', 0.8, '0%', 'A_Stop', 'Assumption: held/blocked transactions are not recoverable by fraudster'),
       ('Cost to investigate one alert', 5, '#,##0.00', 'A_Cost', 'Assumption: analyst time, currency units per alert'), ('Analyst capacity (alerts per day)', 400, '#,##0', 'A_Cap', 'Assumption: team size x alerts per analyst-day'),
       ('Recovery rate on fraud that slips through', 0.05, '0%', 'A_Recov', 'Assumption: post-event recoveries')]
for i, (a, v, fm, nm, note) in enumerate(asm):
    r = 12 + i; put(ws_exp, r, 1, a, bold=True); put(ws_exp, r, 2, v, fm, color=BLUE, bg='FFF9DB'); name(nm, f'Exposure!$B${r}'); ws_exp.cell(r, 3, note).font = F(italic=True, color='777777')
dvp = DataValidation(type='decimal', operator='between', formula1='0', formula2='1', showErrorMessage=True, error='Enter a value between 0% and 100%.'); ws_exp.add_data_validation(dvp); dvp.add('B13'); dvp.add('B16')
section(ws_exp, 18, 1, 'C. Scenario comparison', 5)
hdr(ws_exp, 19, 1, ['Metric', 'Status quo (existing flag)', 'Proposed: Critical tier', 'Proposed: Critical + High'])
put(ws_exp, 20, 1, 'Recall (fraud caught)', bold=True); put(ws_exp, 20, 2, '=Txn_Type!K10', PCT2); put(ws_exp, 20, 3, '=Risk_Model!H22', PCT2); put(ws_exp, 20, 4, '=Risk_Model!H23', PCT2)
put(ws_exp, 21, 1, 'Alerts per day', bold=True); put(ws_exp, 21, 2, '=Txn_Type!J10/D_Days', INT); put(ws_exp, 21, 3, '=Risk_Model!I22', INT); put(ws_exp, 21, 4, '=Risk_Model!I23', INT)
put(ws_exp, 22, 1, 'Fraud value flagged', bold=True); put(ws_exp, 22, 2, '=Txn_Type!G10*B20', MONEY); put(ws_exp, 22, 3, '=Risk_Model!F22', MONEY); put(ws_exp, 22, 4, '=Risk_Model!F22+Risk_Model!F23', MONEY)
put(ws_exp, 23, 1, 'Fraud value prevented', bold=True)
for c in 'BCD': put(ws_exp, 23, 'ABCD'.index(c) + 1, f'={c}22*A_Stop', MONEY)
put(ws_exp, 24, 1, 'Fraud value remaining (after recoveries)', bold=True)
for c in 'BCD': put(ws_exp, 24, 'ABCD'.index(c) + 1, f'=(Txn_Type!$G$10-{c}23)*(1-A_Recov)', MONEY)
put(ws_exp, 25, 1, 'Investigation cost (period)', bold=True)
for c in 'BCD': put(ws_exp, 25, 'ABCD'.index(c) + 1, f'={c}21*D_Days*A_Cost', MONEY)
put(ws_exp, 26, 1, 'Net benefit vs doing nothing', bold=True, bg=MID)
for c in 'BCD': put(ws_exp, 26, 'ABCD'.index(c) + 1, f'={c}23-{c}25', MONEY, bold=True, bg=MID)
put(ws_exp, 27, 1, 'Within analyst capacity?', bold=True)
for c in 'BCD': put(ws_exp, 27, 'ABCD'.index(c) + 1, f'=IF({c}21<=A_Cap,"YES","NO: add analysts")', align='center', bold=True)
put(ws_exp, 28, 1, 'Annualised net benefit', bold=True, bg=MID)
for c in 'BCD': put(ws_exp, 28, 'ABCD'.index(c) + 1, f'={c}26*365/D_Days', MONEY, bold=True, bg=MID)
ws_exp.conditional_formatting.add('B27:D27', FormulaRule(formula=['B27="YES"'], fill=fill('D5F5E3'), font=Font(name='Arial', bold=True, color='1E8449')))
ws_exp.conditional_formatting.add('B27:D27', FormulaRule(formula=['B27<>"YES"'], fill=fill('F5B7B1'), font=Font(name='Arial', bold=True, color='922B21')))
ws_exp.conditional_formatting.add('B26:D26', DataBarRule(start_type='num', start_value=0, end_type='max', color='27AE60'))
bc = BarChart(); bc.type = 'col'; bc.title = 'Fraud value prevented by scenario'; bc.style = 10
bc.add_data(Reference(ws_exp, min_col=2, max_col=4, min_row=23, max_row=23), from_rows=True, titles_from_data=False); bc.set_categories(Reference(ws_exp, min_col=2, max_col=4, min_row=19))
bc.legend = None; bc.roundedCorners = False; bc.x_axis.delete = False; bc.y_axis.delete = False; bc.height = 8; bc.width = 16
ws_exp.add_chart(bc, 'A31')
widths(ws_exp, {'A': 52, 'B': 26, 'C': 26, 'D': 26, 'E': 10})

# =====================================================================  Recommendations
title(ws_rec, 'Fraud-Prevention Rule Recommendations', 'Evidence columns are live links to the analysis sheets.', 6)
hdr(ws_rec, 4, 1, ['#', 'Recommended rule', 'Evidence (live)', 'Action', 'Priority', 'Expected effect'])
rec = [
 ('Hold TRANSFER/CASH_OUT that empties the sender account (amount = full balance).', f'="Precision "&TEXT(Patterns!D6,"0.0%")&", recall "&TEXT(Patterns!E6,"0.0%")&" of all fraud"', 'Real-time hold + step-up authentication', 'P1 - Critical', 'Stops the dominant fraud pattern'),
 ('Add risk points for destinations with zero prior balance (mule accounts).', f'="Matches "&TEXT(Patterns!B7,"#,##0")&" txns; recall "&TEXT(Patterns!E7,"0.0%")', 'Combine with drain rule; never use alone (noisy)', 'P1 - Critical', 'Raises precision of Critical tier'),
 ('Tighten limits 00:00-07:59 (lower hold threshold, extra authentication).', f'="Night fraud rate "&TEXT(Time_Analysis!D33,"0.00%")&" vs day "&TEXT(Time_Analysis!D34,"0.00%")&" ("&TEXT(Time_Analysis!D35,"0.0")&"x) [set Dashboard to All, days 1-31]"', 'Time-of-day risk multiplier', 'P2 - High', 'Cuts attacks when staffing is lowest'),
 ('Replace the existing amount-based flag (isFlaggedFraud) with the scored model.', f'="Existing rule recall only "&TEXT(Txn_Type!K10,"0.00%")&" ("&Patterns!B{m0 + 4}&" frauds missed)"', 'Retire legacy rule after parallel run', 'P1 - Critical', 'Moves recall from ~0.2% to >97%'),
 ('Escalate very large tickets (>= 1M) for TRANSFER/CASH_OUT.', f'="Fraud rate in 1M+ txns: "&TEXT(Patterns!D11,"0.0%")&" vs baseline "&TEXT(Patterns!D5,"0.00%")', 'Manual review above limit; cap at 10M', 'P2 - High', 'Limits per-event loss'),
 ('Monitor TRANSFER-then-CASH_OUT chains on new destination accounts.', f'="Mule destinations: "&TEXT(Patterns!B{mm + 2},"#,##0")&" for "&TEXT(Patterns!B{mm + 1},"#,##0")&" frauds"', 'Graph/velocity monitoring on destinations', 'P3 - Medium', 'Early warning for repeat mules'),
 ('Keep PAYMENT, DEBIT and CASH_IN on low-friction controls.', '="Fraud txns in these types: "&TEXT(Txn_Type!D5+Txn_Type!D7+Txn_Type!D8,"0")', 'No extra friction; sample QA only', 'P3 - Medium', 'Protects customer experience'),
 ('Deploy ML score alongside rules (threshold 0.5) with quarterly retraining.', '="Hold-out AUC "&TEXT(Risk_Model!B30,"0.000")&"; precision "&TEXT(Risk_Model!E38,"0.0%")&", recall "&TEXT(Risk_Model!F38,"0.0%")', 'Champion/challenger run before go-live', 'P2 - High', 'Catches non-drain fraud the rules miss'),
]
for i, (a, e, ac, p, ef) in enumerate(rec):
    r = 5 + i; put(ws_rec, r, 1, i + 1, bold=True, align='center'); put(ws_rec, r, 2, a, align='left'); put(ws_rec, r, 3, e, align='left'); put(ws_rec, r, 4, ac, align='left'); put(ws_rec, r, 5, p, bold=True, align='center'); put(ws_rec, r, 6, ef, align='left')
    ws_rec.row_dimensions[r].height = 48
ws_rec.conditional_formatting.add('E5:E12', FormulaRule(formula=['LEFT($E5,2)="P1"'], fill=fill('F5B7B1'), font=Font(name='Arial', bold=True, color='922B21')))
ws_rec.conditional_formatting.add('E5:E12', FormulaRule(formula=['LEFT($E5,2)="P2"'], fill=fill('FDEBD0'), font=Font(name='Arial', bold=True, color='B9770E')))
ws_rec.conditional_formatting.add('E5:E12', FormulaRule(formula=['LEFT($E5,2)="P3"'], fill=fill('FCF3CF'), font=Font(name='Arial', bold=True, color='7D6608')))
widths(ws_rec, {'A': 5, 'B': 52, 'C': 54, 'D': 38, 'E': 14, 'F': 32})

# =====================================================================  Dashboard body
D = ws_dash
for c in range(1, 20): D.column_dimensions[L(c)].width = 9.5
D.column_dimensions['A'].width = 2
cards = [('TOTAL TRANSACTIONS', '=Txn_Type!B10', INT, NAVY), ('FRAUD TRANSACTIONS', '=Txn_Type!D10', INT, RED), ('FRAUD RATE', '=Txn_Type!E10', PCT2, AMB),
         ('FRAUD VALUE EXPOSED', '=Txn_Type!G10', '#,##0.0,,,"B"', RED), ('AVG FRAUD TICKET', '=Txn_Type!H10', '#,##0.00,,"M"', TEAL), ('EXISTING-RULE RECALL', '=Txn_Type!K10', PCT2, '7D3C98')]
for i, (lab, f, fm, col) in enumerate(cards):
    c0 = 2 + i * 3
    D.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 2); D.merge_cells(start_row=5, start_column=c0, end_row=6, end_column=c0 + 2)
    a = D.cell(4, c0, lab); a.font = F(bold=True, size=9, color='FFFFFF'); a.fill = fill(col); a.alignment = Alignment(horizontal='center', vertical='center')
    b = D.cell(5, c0, f); b.font = F(bold=True, size=20, color=col); b.number_format = fm; b.alignment = Alignment(horizontal='center', vertical='center'); b.fill = fill(LG)
    for rr_ in (4, 5, 6):
        for cc in range(c0, c0 + 3):
            D.cell(rr_, cc).fill = fill(col) if rr_ == 4 else fill(LG)
D.row_dimensions[4].height = 20; D.row_dimensions[5].height = 24; D.row_dimensions[6].height = 24
D.merge_cells('B8:S8'); D['B8'] = 'INTERACTIVE SCOPE  -  pick values in the yellow cells; Time_Analysis, the hourly chart and scope KPIs update'; D['B8'].font = F(bold=True, color='FFFFFF'); D['B8'].fill = fill(TEAL)
for c in range(2, 20): D.cell(8, c).fill = fill(TEAL)
for lab, col in [('Transaction type', 'B'), ('Day from', 'G'), ('Day to', 'K')]:
    D[f'{col}10'] = lab; D[f'{col}10'].font = F(bold=True)
for cell, v in [('E10', 'All'), ('I10', 1), ('M10', 31)]:
    D.merge_cells(f'{cell}:{chr(ord(cell[0]) + 1)}10'); D[cell] = v; D[cell].font = F(bold=True, size=12, color=BLUE); D[cell].fill = fill('FFF2CC'); D[cell].alignment = Alignment(horizontal='center'); D[cell].border = BOX
D['Q10'] = '=IF(Sel_Type="All","*",Sel_Type)'; D['Q10'].font = F(color='FFFFFF')
dv1 = DataValidation(type='list', formula1='"All,CASH_IN,CASH_OUT,DEBIT,PAYMENT,TRANSFER"', allow_blank=False, showErrorMessage=True, errorTitle='Invalid type', error='Pick a type from the list.')
dv2 = DataValidation(type='whole', operator='between', formula1='1', formula2='31', showErrorMessage=True, errorTitle='Invalid day', error='Enter a day between 1 and 31.')
D.add_data_validation(dv1); D.add_data_validation(dv2); dv1.add('E10'); dv2.add('I10'); dv2.add('M10')
D.merge_cells('B12:S12'); D['B12'] = '="SELECTED SCOPE: "&Sel_Type&", days "&Sel_D1&"-"&Sel_D2'; D['B12'].font = F(bold=True, color=NAVY, size=11)
sc_ = f'cb_Type,Sel_TypeCrit,cb_Day,">="&Sel_D1,cb_Day,"<="&Sel_D2'
for i, (lab, f, fm) in enumerate([('Transactions', f'=SUMIFS(cb_Txns,{sc_})', INT), ('Fraud txns', f'=SUMIFS(cb_Fraud,{sc_})', INT), ('Fraud rate', '=IF(B14=0,0,E14/B14)', PCT2),
                                  ('Fraud value', f'=SUMIFS(cb_FAmt,{sc_})', MONEY), ('Peak fraud hour', '=Time_Analysis!D31', '00":00"')]):
    c0 = 2 + i * 3
    D.merge_cells(start_row=13, start_column=c0, end_row=13, end_column=c0 + 2); D.merge_cells(start_row=14, start_column=c0, end_row=14, end_column=c0 + 2)
    a = D.cell(13, c0, lab); a.font = F(bold=True, size=9, color='555555'); a.alignment = Alignment(horizontal='center')
    b = D.cell(14, c0, f); b.font = F(bold=True, size=14, color=NAVY); b.number_format = fm; b.alignment = Alignment(horizontal='center')
    for cc in range(c0, c0 + 3): D.cell(13, cc).border = Border(top=Side(style='medium', color=TEAL)); D.cell(14, cc).fill = fill(LG)
D['E14'] = f'=SUMIFS(cb_Fraud,{sc_})'; D['H14'] = '=IF(B14=0,0,E14/B14)'
# fix: layout cells so formulas reference right cells (txns B14, fraud E14, rate H14, value K14, peak N14)
D['K14'] = f'=SUMIFS(cb_FAmt,{sc_})'; D['K14'].number_format = MONEY; D['N14'] = '=Time_Analysis!D31'
D['B14'] = f'=SUMIFS(cb_Txns,{sc_})'
# charts
def bar(ws, anchor, title_, ref_d, ref_c, fmt=None, w=14.5, h=7.5, line=False, fillc=None):
    ch = LineChart() if line else BarChart()
    if not line: ch.type = 'col'
    ch.title = title_; ch.add_data(ref_d, titles_from_data=True); ch.set_categories(ref_c)
    ch.legend = None; ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False; ch.width = w; ch.height = h
    if fmt: ch.y_axis.number_format = fmt
    if fillc and not line: ch.series[0].graphicalProperties.solidFill = fillc
    ws.add_chart(ch, anchor)
D.merge_cells('B16:S16'); D['B16'] = 'FRAUD ANALYTICS'; D['B16'].font = F(bold=True, color='FFFFFF'); [setattr(D.cell(16, c), 'fill', fill(NAVY)) for c in range(2, 20)]
bar(D, 'B17', 'Fraud transactions by type', Reference(ws_type, min_col=4, min_row=4, max_row=9), Reference(ws_type, min_col=1, min_row=5, max_row=9), fillc='C0392B')
bar(D, 'J17', 'Fraud rate by hour (selected scope)', Reference(ws_time, min_col=4, min_row=4, max_row=28), Reference(ws_time, min_col=1, min_row=5, max_row=28), fmt='0%', fillc='E67E22')
bar(D, 'B33', 'Fraud transactions by amount band', Reference(ws_amt, min_col=3, min_row=4, max_row=tr - 1), Reference(ws_amt, min_col=1, min_row=5, max_row=tr - 1), fillc='0F7B8A')
dn2 = DoughnutChart(); dn2.title = 'Fraud caught by risk tier'; dn2.add_data(Reference(ws_risk, min_col=3, min_row=21, max_row=25), titles_from_data=True); dn2.set_categories(Reference(ws_risk, min_col=1, min_row=22, max_row=25))
dn2.roundedCorners = False; dn2.legend.position = 'r'; dn2.legend.overlay = False; dn2.width = 14.5; dn2.height = 7.5; D.add_chart(dn2, 'J33')
D.merge_cells('B49:S49'); D['B49'] = 'KEY INSIGHTS (auto-generated)'; D['B49'].font = F(bold=True, color='FFFFFF'); [setattr(D.cell(49, c), 'fill', fill(NAVY)) for c in range(2, 20)]
ins = ['="1.  Fraud occurs only in TRANSFER ("&TEXT(Txn_Type!E9,"0.00%")&" rate) and CASH_OUT ("&TEXT(Txn_Type!E6,"0.00%")&"); all other types are clean."',
       '="2.  Fraud is flat across the clock, but legitimate traffic is not: the 00:00-07:59 fraud rate is "&TEXT(Time_Analysis!D33,"0.00%")&" vs "&TEXT(Time_Analysis!D34,"0.00%")&" in daytime."',
       '="3.  The pattern ""account fully drained"" has precision "&TEXT(Patterns!D6,"0.0%")&" and recall "&TEXT(Patterns!E6,"0.0%")&"."',
       '="4.  The bank\'s existing rule catches only "&TEXT(Txn_Type!K10,"0.00%")&" of fraud ("&TEXT(Txn_Type!J10,"0")&" of "&TEXT(Txn_Type!D10,"#,##0")&")."',
       '="5.  Estimated exposure: "&TEXT(Txn_Type!G10/1000000000,"#,##0.0")&"B currency units over 31 days; proposed Critical+High tiers recall "&TEXT(Exposure!D20,"0.0%")&" at "&TEXT(Exposure!D21,"#,##0")&" alerts/day."']
for i, f in enumerate(ins): D.merge_cells(start_row=50 + i, start_column=2, end_row=50 + i, end_column=19); D.cell(50 + i, 2, f).font = F(size=10)
D.merge_cells('B56:S56'); D['B56'] = 'TOP 10 ALERTS TO INVESTIGATE FIRST'; D['B56'].font = F(bold=True, color='FFFFFF'); [setattr(D.cell(56, c), 'fill', fill(RED)) for c in range(2, 20)]
for j, (h, c0, sp) in enumerate([('Rank', 2, 1), ('Txn ID', 3, 2), ('Type', 5, 2), ('Amount', 7, 3), ('Destination', 10, 3), ('Rule score', 13, 2), ('Tier', 15, 2), ('Fraud?', 17, 2)]):
    if sp > 1: D.merge_cells(start_row=57, start_column=c0, end_row=57, end_column=c0 + sp - 1)
    x = D.cell(57, c0, h); x.font = F(bold=True, size=9); x.fill = fill(MID); x.alignment = Alignment(horizontal='center')
    for cc in range(c0, c0 + sp): D.cell(57, cc).fill = fill(MID)
for k in range(10):
    r = 58 + k; q = 5 + k
    for src, c0, sp, fm in [(f'=Alert_Queue!A{q}', 2, 1, '0'), (f'=Alert_Queue!B{q}', 3, 2, None), (f'=Alert_Queue!C{q}', 5, 2, None), (f'=Alert_Queue!D{q}', 7, 3, MONEY), (f'=Alert_Queue!F{q}', 10, 3, None),
                            (f'=Alert_Queue!H{q}', 13, 2, '0'), (f'=Alert_Queue!J{q}', 15, 2, None), (f'=Alert_Queue!M{q}', 17, 2, None)]:
        if sp > 1: D.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c0 + sp - 1)
        x = D.cell(r, c0, src); x.font = F(size=9); x.alignment = Alignment(horizontal='center')
        if fm: x.number_format = fm
D.conditional_formatting.add('O58:O67', FormulaRule(formula=['$O58="Critical"'], fill=fill('E74C3C'), font=Font(name='Arial', bold=True, color='FFFFFF')))
D.conditional_formatting.add('O58:O67', FormulaRule(formula=['$O58="High"'], fill=fill('F39C12'), font=Font(name='Arial', bold=True, color='FFFFFF')))
D.conditional_formatting.add('Q58:Q67', FormulaRule(formula=['$Q58="YES"'], fill=fill('F5B7B1'), font=Font(name='Arial', bold=True, color='922B21')))
D.freeze_panes = 'A4'

# =====================================================================  README
title(ws_readme, 'FraudScope: Banking Fraud Investigation System', 'Built on the PaySim synthetic mobile-money dataset (6,362,620 transactions). Tools: Python (pandas, scikit-learn), SQL, Excel (this file), Power BI-ready exports.', 6)
widths(ws_readme, {'A': 26, 'B': 90})
section(ws_readme, 4, 1, 'Sheet guide (click to jump)', 2)
guide = [('Dashboard', 'KPI cards, interactive scope selectors, charts, auto-generated insights, top-10 alerts'), ('Txn_Type', 'Fraud rate and value by transaction type (SUMIFS on the full-data cube)'),
         ('Time_Analysis', 'Hourly and daily fraud profile, night-vs-day multiple; responds to Dashboard selectors'), ('Amount_Analysis', 'Fraud by amount band; fraud vs legitimate ticket size'),
         ('Patterns', 'Candidate behaviour rules with precision, recall and lift; existing-rule audit; mule indicators'), ('Exposure', 'Financial exposure, assumptions, scenario business case'),
         ('Risk_Model', 'Editable rule-score weights, tiers/SLA, full-data tier performance, ML metrics'), ('Alert_Queue', 'Live top-50 investigation queue (re-ranks when weights change)'),
         ('Recommendations', 'Eight fraud-prevention rules with live evidence'), ('Txn_Data', '26,213-row investigator extract (Excel Table) with live scoring formulas'), ('Cube_Data', 'Type x day x hour aggregate of ALL 6.36M transactions (Excel Table)')]
for i, (s, dsc) in enumerate(guide):
    r = 5 + i; c = ws_readme.cell(r, 1, s); c.hyperlink = f"#'{s}'!A1"; c.font = F(bold=True, color='0563C1', underline='single'); ws_readme.cell(r, 2, dsc).font = F()
section(ws_readme, 17, 1, 'Data & method notes', 2)
notes = ['Excel holds at most 1,048,576 rows, so the 6.36M-row file cannot be loaded as-is. All headline numbers come from Cube_Data (a lossless type x day x hour aggregation of the full file).',
         'Txn_Data is a case-control extract: ALL 8,213 frauds + 18,000 random legitimate transactions. Use it for investigation workflow and live scoring, not for population rates.',
         'Blue font = hardcoded inputs / Python-computed values. Black = formulas. Yellow fill = cells meant to be edited.',
         'Hour = (step - 1) mod 24 and Day = (step - 1) div 24 + 1; the dataset covers 744 hourly steps (31 days).',
         'Amounts are simulated currency units (no real currency).',
         'PaySim is synthetic: fraud is almost perfectly identifiable by the "drained account" pattern. Treat accuracy figures as an upper bound; recalibrate on real bank data.',
         'Pivot tables / slicers: Txn_Data and Cube_Data are Excel Tables, so Insert > PivotTable or Slicer works in two clicks. Native pivots were not generated programmatically.',
         'Power BI: load /powerbi/*.csv and follow powerbi/PowerBI_Build_Guide.md. SQL equivalents of every analysis are in /sql.']
for i, n_ in enumerate(notes):
    c = ws_readme.cell(18 + i, 1, f'{i + 1}.'); c.alignment = Alignment(horizontal='right', vertical='top'); c.font = F(bold=True)
    c = ws_readme.cell(18 + i, 2, n_); c.font = F(); c.alignment = Alignment(wrap_text=True, vertical='top'); ws_readme.row_dimensions[18 + i].height = 32

# print setup + tab colours
for w_, colr in [(ws_dash, RED), (ws_type, TEAL), (ws_time, TEAL), (ws_amt, TEAL), (ws_pat, TEAL), (ws_exp, AMB), (ws_risk, AMB), (ws_q, RED), (ws_rec, '27AE60'), (ws_data, '7F8C8D'), (ws_cube, '7F8C8D'), (ws_readme, NAVY)]:
    w_.sheet_properties.tabColor = colr; w_.page_setup.orientation = 'landscape'; w_.page_setup.fitToWidth = 1; w_.page_setup.fitToHeight = 0; w_.sheet_properties.pageSetUpPr.fitToPage = True
if len(sys.argv) > 2:  # preview build: shrink print areas of the big data sheets
    ws_data.print_area = 'A1:U40'; ws_cube.print_area = 'A1:H40'
wb.active = 1
wb.save(OUT); print('saved', OUT)
