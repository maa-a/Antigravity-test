"""まとめ資料に「★実行手順（神戸12月23日時点）」シートを追加する。

使い方: python3 execution_sheet.py <まとめ資料.xlsx> <販売管理(神戸日報).xlsx>
前提：まとめ資料に「1-3.案件別の払出数量」「SAP 12.29（参照用）」がある（kobe_move_sheet.py 実行済み）。
"""
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter as CL, column_index_from_string as C

book, daily = sys.argv[1], sys.argv[2]
TITLE = '★実行手順（神戸12月23日時点）'
wb = openpyxl.load_workbook(book)
if TITLE in wb.sheetnames:
    del wb[TITLE]

# 神戸 12/16〜12/23 の販売数（AJ列）
kd = openpyxl.load_workbook(daily, read_only=True, data_only=True)['26.12.25神戸-1 12月(23日まで) 販売日報']
sales = {}
for r in kd.iter_rows(min_row=9, max_row=60, values_only=True):
    if r[C('E') - 1]:
        sales[str(r[C('E') - 1])] = r[C('AJ') - 1] or 0

sp = wb['SAP 12.29（参照用）']
last = sp.max_row
SAP = "'SAP 12.29（参照用）'!"
rng = lambda col: f'{SAP}${col}$2:${col}${last}'
sumif = lambda cell, loc: f'=SUMIFS({rng("F")},{rng("B")},{cell},{rng("D")},"{loc}")'
s13 = wb['1-3.案件別の払出数量']; S13 = "'1-3.案件別の払出数量'!"
items = [(r, str(s13.cell(r, 2).value), s13.cell(r, 3).value, s13.cell(r, 4).value, s13.cell(r, 5).value or 1)
         for r in range(7, s13.max_row + 1) if s13.cell(r, 3).value and str(s13.cell(r, 3).value).startswith('CX2509')]

F = 'Calibri'
th = Side(style='thin', color='A6A6A6'); BD = Border(left=th, right=th, top=th, bottom=th)
TF = PatternFill('solid', fgColor='D9E1F2')
ws = wb.create_sheet(TITLE, 1)
cols = [  # (見出し, 幅, 見出し色)
 ('No.', 5, '305496'), ('品目コード', 21, '305496'), ('品目名', 34, '305496'), ('入数', 6, '305496'),
 ('SAP 12/29\nCX01 CX催事', 11, '7F7F7F'), ('SAP 12/29\nDB00 DBS倉庫', 11, '7F7F7F'), ('SAP 12/29\nZZ01 その他', 11, '7F7F7F'),
 ('手順①\n案件①差異分\n払出数', 12, '548235'), ('手順①\n案件②神戸販売分\n払出数（12月分）', 14, '548235'), ('払出元', 11, '548235'),
 ('手順①の後の\n払出元の残り', 12, '548235'),
 ('手順②\n倉庫移動数\nDB00→CX01', 12, 'C65911'),
 ('手順③\n神戸の販売数\n12/16〜12/23\n(SPJ日報の単位)', 14, '2F75B5'), ('販売数\n(SAP単位)\n＝販売数×入数', 12, '2F75B5'),
 ('払い出さない数\n(1-3シートN列)', 13, '2F75B5'),
 ('手順④\n案件②で払い出す数\n＝販売数−払い出さない数', 15, '7030A0'), ('12/24以降に\n繰り越す\n払い出さない数', 12, '7030A0'),
 ('残在庫\nCX01 CX催事', 11, '404040'), ('残在庫\nDB00 DBS倉庫', 11, '404040'), ('残在庫\nZZ01 その他', 11, '404040'),
 ('残在庫\n合計', 11, '404040'), ('注意', 42, '305496')]
ncol = len(cols)
for i, (_, w, _) in enumerate(cols, 1): ws.column_dimensions[CL(i)].width = w


def banner(r, text, size=10, bold=False, color='000000', h=18):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
    c = ws.cell(r, 1, text); c.font = Font(name=F, size=size, bold=bold, color=color)
    c.alignment = Alignment(wrap_text=True, vertical='center'); ws.row_dimensions[r].height = h

banner(1, '★実行手順：このシートの順番どおりに処理する（神戸会場 12/16〜12/23 の販売分まで）', 14, True, h=26)
banner(2, '手順①（緑）12月の払出：案件①差異分と案件②神戸販売分を払い出す　→　手順②（オレンジ）倉庫移動：DB00 DBS倉庫からCX01 CX催事へ移動', 11, True, '375623', 20)
banner(3, '→　手順③（青）神戸12/23までの販売数を確認　→　手順④（紫）案件②で「販売数−払い出さない数」を払い出す　→　残在庫（グレー）がSAPに残る数', 11, True, '375623', 20)
banner(4, '・在庫はSAP 12/29（品目コード＋保管場所コードで参照）。宿儺の指風お菓子はSAP上ZZ01 その他にあるので、ZZ01から払い出す（倉庫移動なし）。　'
          '・12/24以降（1月分）の販売分は、販売数をそのまま払い出す（「繰り越す払い出さない数」がある品目だけ、その数を引く）。　'
          '・残在庫には、神戸会場にあってまだ売れていない分も含まれる。', 10, h=44)
H = 6
for i, (h, _, col) in enumerate(cols, 1):
    c = ws.cell(H, i, h); c.font = Font(name=F, bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=col); c.border = BD
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[H].height = 70

fills = {8: 'E2EFDA', 9: 'E2EFDA', 11: 'E2EFDA', 12: 'FCE4D6', 13: 'DDEBF7', 14: 'DDEBF7', 15: 'DDEBF7', 16: 'E4DFEC', 17: 'E4DFEC',
         18: 'EDEDED', 19: 'EDEDED', 20: 'EDEDED', 21: 'D9D9D9'}
notes = {
 'CX2509JKSSKFINGER': '1セット＝10本。日報の販売数はセット数（70セット＝700本）。神戸納品500セット＝5,000本。ZZ01から払い出す（倉庫移動なし）。残在庫11,300本のうち4,300本は神戸会場の未販売分。',
 'CX2509JKSDTPCHCLP2': 'JANなし。ポーチ入りクリップセットと同じ販売数（40）を払い出す。',
 'CX2509JKSIRG-GE17': '販売数2は遠藤さん持ち込み1個を含む。',
 'CX2509JKSIFC-IU': '12/23までの販売0 → 払い出さない数1を12/24以降の販売分から引く。',
 'CX2509JKSBBDG-KG5': '神戸へ追加納品あり（12/17出荷・12/24出荷 各2,000、合計4,700）。全部売れても12月払出後のCX01の残りで足りる。',
 'CX2509JKSBBDG-SJ9': '神戸へ追加納品あり（12/17出荷・12/24出荷 各2,700、合計7,100）。全部売れても12月払出後のCX01の残りで足りる。',
 'CX2509JKSPOSC-KG5': '日報はセット数（×5）。', 'CX2509JKSPOSC-SJ9': '日報はセット数（×9）。',
}
r = H + 1; k = 1; clp_row = None
for r13, jan, code, name, pk in items:
    snack = code == 'CX2509JKSSKFINGER'
    if snack: pk = 10
    for i, x in enumerate([k, code, name, pk], 1): ws.cell(r, i, x)
    ws.cell(r, 5, sumif(f'$B{r}', 'CX01')); ws.cell(r, 6, sumif(f'$B{r}', 'DB00')); ws.cell(r, 7, sumif(f'$B{r}', 'ZZ01'))
    ws.cell(r, 8, f'={S13}G{r13}'); ws.cell(r, 9, f'={S13}K{r13}')
    ws.cell(r, 10, 'ZZ01 その他' if snack else 'CX01 CX催事')
    ws.cell(r, 11, f'=G{r}-H{r}-I{r}' if snack else f'=E{r}-H{r}-I{r}')
    ws.cell(r, 12, 0 if snack else f'=MAX(0,P{r}-K{r})')
    if code == 'CX2509JKSDTPCHCLP2':
        ws.cell(r, 13, f'=M{clp_row}' if clp_row else sales.get('4515142545235', 0))
    else:
        ws.cell(r, 13, sales.get(jan, 0))
    if code == 'CX2509JKSDTPCHCLP': clp_row = r
    ws.cell(r, 14, f'=M{r}*D{r}')
    ws.cell(r, 15, f'={S13}N{r13}')
    ws.cell(r, 16, f'=MAX(0,N{r}-O{r})')
    ws.cell(r, 17, f'=MAX(0,O{r}-N{r})')
    if snack:
        ws.cell(r, 18, f'=E{r}'); ws.cell(r, 19, f'=F{r}'); ws.cell(r, 20, f'=G{r}-H{r}-I{r}-P{r}')
    else:
        ws.cell(r, 18, f'=E{r}-H{r}-I{r}+L{r}-P{r}'); ws.cell(r, 19, f'=F{r}-L{r}'); ws.cell(r, 20, f'=G{r}')
    ws.cell(r, 21, f'=R{r}+S{r}+T{r}')
    chk = f'IF(S{r}<0,"DB00の在庫不足。",IF(R{r}<0,"CX01がマイナス。",""))'
    ws.cell(r, 22, f'={chk}&"{notes.get(code, "")}"')
    for cc in range(1, ncol + 1):
        cell = ws.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if cc in fills: cell.fill = PatternFill('solid', fgColor=fills[cc])
        if 4 <= cc <= 21 and cc != 10: cell.number_format = '#,##0;[Red]-#,##0'
        if cc == 22: cell.alignment = Alignment(wrap_text=True, vertical='top')
    for cc in (8, 9, 12, 16): ws.cell(r, cc).font = Font(name=F, bold=True)
    if code in notes and len(notes[code]) > 30: ws.row_dimensions[r].height = 30
    r += 1; k += 1
end = r - 1
ws.cell(r, 3, '合計').font = Font(name=F, bold=True)
for cc in list(range(5, 10)) + list(range(11, 22)):
    L = CL(cc); ws.cell(r, cc, f'=SUM({L}{H+1}:{L}{end})').number_format = '#,##0'
for cc in range(1, ncol + 1):
    ws.cell(r, cc).fill = TF; ws.cell(r, cc).border = BD; ws.cell(r, cc).font = Font(name=F, bold=True)
banner(r + 2, '出典：SAP 12/29（26.12.29sap呪術.xlsx）、神戸会場 販売日報 12/16〜12/23（販売管理_呪術廻戦展懐玉_玉折_渋谷事変.xlsx「26.12.25神戸-1 12月(23日まで) 販売日報」AJ列）、払い出さない数＝1-3シートN列。', 9)
ws.freeze_panes = f'D{H+1}'
ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.active = 1
wb.save(book)
print('rows', end - H)
