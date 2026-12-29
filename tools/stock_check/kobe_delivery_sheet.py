"""まとめ資料に「1-5.神戸会場 納品記録」シートを追加する（出荷指示ファイルの4.記入用から）。

使い方: python3 kobe_delivery_sheet.py <まとめ資料.xlsx> <最新の神戸出荷指示.xlsm> <販売管理(神戸日報).xlsx>
"""
import sys
from collections import OrderedDict
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter as CL, column_index_from_string as C

book, ship, daily = sys.argv[1], sys.argv[2], sys.argv[3]
TITLE = '1-5.神戸会場 納品記録'
wb = openpyxl.load_workbook(book)
if TITLE in wb.sheetnames:
    del wb[TITLE]

sw = openpyxl.load_workbook(ship, read_only=True, data_only=True)['4.記入用']
rows = []
for r in sw.iter_rows(min_row=2, values_only=True):
    if r[4] and r[2]:
        rows.append(dict(id=r[0], shop=r[1], ship=str(r[2]), arrive=str(r[3]), jan=str(r[4]), name=r[5], qty=r[6]))
dates = list(OrderedDict.fromkeys((x['ship'], x['arrive']) for x in rows))
items = OrderedDict()
for x in rows:
    items.setdefault(x['jan'], {'name': x['name']})[(x['ship'], x['arrive'])] = x['qty']

kd = openpyxl.load_workbook(daily, read_only=True, data_only=True)['26.12.25神戸-1 12月(23日まで) 販売日報']
ar = {str(r[C('E') - 1]): r[C('AR') - 1] for r in kd.iter_rows(min_row=9, max_row=60, values_only=True) if r[C('E') - 1]}
code = {}
for r in wb['SAP 12.29（参照用）'].iter_rows(min_row=2, values_only=True):
    if r[1]: code.setdefault(str(r[0]), r[1])

F = 'Calibri'
th = Side(style='thin', color='A6A6A6'); BD = Border(left=th, right=th, top=th, bottom=th)
ws = wb.create_sheet(TITLE, wb.sheetnames.index('1-4.神戸販売分の倉庫移動') + 1)
fmt = lambda d: f'{d[4:6].lstrip("0")}/{d[6:].lstrip("0")}'
hdr = ['No.', 'JAN', '品目コード', '品目名'] + [f'{fmt(s)}出荷\n（{fmt(a)}着）' for s, a in dates] + ['納品 合計\n（出荷指示）', 'SPJ日報の\n納品数（AR列）', '一致', '備考']
widths = [5, 15, 21, 40] + [11] * len(dates) + [12, 12, 7, 40]
ncol = len(hdr)
for i, w in enumerate(widths, 1): ws.column_dimensions[CL(i)].width = w


def banner(r, text, size=10, bold=False, h=18):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
    c = ws.cell(r, 1, text); c.font = Font(name=F, size=size, bold=bold)
    c.alignment = Alignment(wrap_text=True, vertical='center'); ws.row_dimensions[r].height = h

banner(1, '神戸会場（神戸阪急本館9階催場・12/16〜1/7）納品記録', 14, True, 26)
banner(2, '出典：神戸 出荷指示（1224出荷_呪術廻戦展_神戸_出荷指示ver.1.1.xlsm「4.記入用」、12/11・12/17・12/24出荷分を含む）。数量は出荷指示の単位（ポストカード・宿儺の指風お菓子はセット数：お菓子1セット＝10本）。')
banner(3, '追加納品：12/17出荷（12/18着）と12/24出荷（12/25着）で、ブラインド缶バッジ懐玉玉折 各2,000、渋谷事変 各2,700。SPJ日報では12/19・12/25に入荷として記録。', 10, True, 30)
H = 5
for i, h in enumerate(hdr, 1):
    c = ws.cell(H, i, h); c.font = Font(name=F, bold=True, color='FFFFFF'); c.border = BD
    c.fill = PatternFill('solid', fgColor='C65911' if 5 < i <= 4 + len(dates) else '305496')
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[H].height = 40
r = H + 1; k = 1
for jan, d in items.items():
    vals = [k, jan, code.get(jan, ''), d['name']] + [d.get(dt) for dt in dates]
    for i, x in enumerate(vals, 1): ws.cell(r, i, x)
    tc = 5 + len(dates)
    ws.cell(r, tc, f'=SUM({CL(5)}{r}:{CL(4+len(dates))}{r})')
    ws.cell(r, tc + 1, ar.get(jan))
    ws.cell(r, tc + 2, f'=IF({CL(tc+1)}{r}="","",IF({CL(tc)}{r}={CL(tc+1)}{r},"○","×"))')
    note = ''
    if jan == '4515142545228': note = '500セット＝5,000本（1セット＝10本）。JLDから納品。'
    if jan == '4515142545341': note = '出荷1。ほかに遠藤さん持ち込み1個。'
    ws.cell(r, tc + 3, note)
    for cc in range(1, ncol + 1):
        cell = ws.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if 5 <= cc <= tc + 1: cell.number_format = '#,##0'
        if cc == 2: cell.number_format = '@'
    for cc in range(6, 5 + len(dates)):
        if ws.cell(r, cc).value: ws.cell(r, cc).fill = PatternFill('solid', fgColor='FCE4D6'); ws.cell(r, cc).font = Font(name=F, bold=True)
    ws.cell(r, tc + 2).alignment = Alignment(horizontal='center')
    r += 1; k += 1
end = r - 1
ws.cell(r, 4, '合計').font = Font(name=F, bold=True)
for cc in range(5, 7 + len(dates)):
    ws.cell(r, cc, f'=SUM({CL(cc)}{H+1}:{CL(cc)}{end})').number_format = '#,##0'
for cc in range(1, ncol + 1):
    ws.cell(r, cc).fill = PatternFill('solid', fgColor='D9E1F2'); ws.cell(r, cc).border = BD; ws.cell(r, cc).font = Font(name=F, bold=True)
ws.freeze_panes = f'E{H+1}'
ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(book)
print('items', end - H, 'dates', dates)
