"""札幌・石川・仙台開催分 検品差異の清算資料（SPJ様向け・2026年12月処理）。"""
import math
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import column_index_from_string as C, get_column_letter as CL
from openpyxl.workbook.properties import CalcProperties

U = '/root/.claude/uploads/7de773b2-4cca-50f1-960e-e8b509417579/'
wbd = openpyxl.load_workbook(U + '130c8dc6-____________2____________.xlsx', data_only=True)
main = wbd['呪術廻戦2期展 数量差異']
chk = wbd['10.16＆11.20DBS検品+SPJ検品 差異チェック']
det = {}
for r in chk.iter_rows(min_row=4, max_row=45, values_only=True):
    if r[C('P') - 1]:
        det[str(r[C('P') - 1])] = dict(ship=r[C('U') - 1], sold=r[C('Y') - 1])
EXCLUDE = {'4515142545297': '五条 悟 イメージリング（#15）', '4515142545303': '五条 悟 イメージリング（#17）', '4515142545341': '夏油 傑 イメージリング（#17）'}
UNIT = {'4515142545105': 'セット', '4515142545112': 'セット', '4515142545228': 'セット'}

F = 'Calibri'
th = Side(style='thin', color='A6A6A6'); BD = Border(left=th, right=th, top=th, bottom=th)
HF = PatternFill('solid', fgColor='305496'); TF = PatternFill('solid', fgColor='D9E1F2'); SF = PatternFill('solid', fgColor='F2F2F2')
NUM = '#,##0'; YEN = '"¥"#,##0'

wb = openpyxl.Workbook()
ws = wb.active; ws.title = '清算明細'
cols = [('No.', 5), ('JAN', 15), ('商品名', 58), ('単位', 7), ('上代\n(税込)', 9), ('卸値(税込)\n上代×67%', 11),
        ('総出荷数\n(3会場)', 10), ('総販売数\n(3会場)', 10), ('理論在庫\n(出荷−販売)', 11), ('倉庫検品数\n(10/16・11/20)', 13),
        ('差異数\n(理論−検品)', 11), ('清算数', 8), ('清算額\n(税込)', 12), ('清算額\n(税抜)', 12)]
ncol = len(cols)
for i, (_, w) in enumerate(cols, 1): ws.column_dimensions[CL(i)].width = w


def line(r, text, size=10, bold=False, color='000000', h=18, align='left'):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
    c = ws.cell(r, 1, text); c.font = Font(name=F, size=size, bold=bold, color=color)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True); ws.row_dimensions[r].height = h

line(1, '呪術廻戦展（懐玉・玉折／渋谷事変）　札幌・石川・仙台開催分　検品差異 清算明細', 14, True, h=26)
line(2, '清算月：2026年12月　　対象：札幌・石川・仙台会場から倉庫（DBS）へ返送された商品の検品差異　　清算単価：上代（税込）× 67%', 10)
line(3, '差異数 ＝ 理論在庫（3会場への総出荷数 − 総販売数）− 倉庫検品数（2026/10/16・11/20 検品結果）。差異数がプラスの商品のみ清算の対象とします（マイナスの商品は清算しません）。', 10, h=30)

H = 5
for i, (h, _) in enumerate(cols, 1):
    c = ws.cell(H, i, h); c.font = Font(name=F, bold=True, color='FFFFFF'); c.fill = HF; c.border = BD
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[H].height = 46

r = H + 1; k = 1
for row in main.iter_rows(min_row=6, values_only=True):
    jan = row[0]
    if not jan or not row[8] or row[8] <= 0 or str(jan) in EXCLUDE:
        continue
    j = str(jan); d = det[j]
    vals = [k, j, row[2], UNIT.get(j, '個'), row[3], row[5], d['ship'], d['sold']]
    for i, x in enumerate(vals, 1): ws.cell(r, i, x)
    ws.cell(r, 9, f'=G{r}-H{r}')
    ws.cell(r, 10, row[7])
    ws.cell(r, 11, f'=I{r}-J{r}')
    ws.cell(r, 12, f'=K{r}')
    ws.cell(r, 13, f'=ROUND(F{r}*L{r},0)')
    ws.cell(r, 14, f'=M{r}/1.1')
    for cc in range(1, ncol + 1):
        cell = ws.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if cc in (5, 6, 13, 14): cell.number_format = YEN
        elif cc >= 7: cell.number_format = NUM
        if cc in (1, 4): cell.alignment = Alignment(horizontal='center')
        if cc == 2: cell.number_format = '@'
    ws.cell(r, 6).number_format = '"¥"#,##0'
    ws.cell(r, 12).font = Font(name=F, bold=True); ws.cell(r, 13).font = Font(name=F, bold=True)
    if k % 2 == 0:
        for cc in range(1, ncol + 1): ws.cell(r, cc).fill = SF
    r += 1; k += 1
end = r - 1
ws.cell(r, 3, '合計').font = Font(name=F, bold=True)
for cc, fmt in ((11, NUM), (12, NUM), (13, YEN), (14, YEN)):
    L = CL(cc); c = ws.cell(r, cc, f'=SUM({L}{H+1}:{L}{end})'); c.number_format = fmt
for cc in range(1, ncol + 1):
    ws.cell(r, cc).fill = TF; ws.cell(r, cc).border = BD; ws.cell(r, cc).font = Font(name=F, bold=True)
tot = r

# 清算額のまとめ
r = tot + 2
for label, f, fmt in (('清算額（税込）', f'=M{tot}', YEN), ('うち消費税（10%）', f'=M{tot}-ROUND(M{tot}/1.1,0)', YEN), ('清算額（税抜）', f'=ROUND(M{tot}/1.1,0)', YEN)):
    ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
    a = ws.cell(r, 10, label); a.font = Font(name=F, bold=True); a.alignment = Alignment(horizontal='right'); a.fill = TF; a.border = BD
    for cc in (11, 12): ws.cell(r, cc).border = BD; ws.cell(r, cc).fill = TF
    ws.merge_cells(start_row=r, start_column=13, end_row=r, end_column=14)
    b = ws.cell(r, 13, f); b.number_format = fmt; b.font = Font(name=F, bold=True, size=12 if '税込' in label else 10); b.border = BD
    ws.cell(r, 14).border = BD
    r += 1

r += 1
notes = [
 '【備考】',
 '・ポストカードセット（5枚入／9枚入）と宿儺の指風お菓子は、セット単位で計算しています（単価は1セットあたり）。',
 '・会場でご報告いただいた不良品も、倉庫での検品時に不良として計上されていない場合があるため、差異数に含めています。',
 '・下記の3商品は、差異の確認の結果、在庫の所在が確認できたため清算の対象外としています。',
]
for t in notes:
    line(r, t, 10, t.startswith('【'), h=18); r += 1
for j, nm in EXCLUDE.items():
    row = next(x for x in main.iter_rows(min_row=6, values_only=True) if str(x[0]) == j)
    line(r, f'　　{nm}（JAN {j}）　差異数 {row[8]}　→　清算対象外（所在確認済み）', 10, h=18); r += 1

ws.freeze_panes = f'D{H+1}'
ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = f'{H}:{H}'

wb.calculation = CalcProperties(fullCalcOnLoad=True)
out = '/home/user/Antigravity-test/output/呪術廻戦展_札幌石川仙台_検品差異清算_2026年12月.xlsx'
wb.save(out); print(out, 'rows', end - H)
