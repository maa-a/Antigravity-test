"""まとめ資料に「1-4.神戸販売分の倉庫移動」シートと「SAP 12.29（参照用）」シートを追加する。

使い方: python3 kobe_move_sheet.py <まとめ資料.xlsx> <SAP在庫(XTab DS_1).xlsx> <MAPPA照合.xlsx>
（まとめ資料を december_summary.py で作り直したら、続けてこのスクリプトを実行する）
"""
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter as CL

book, sap_path, mappa_path = sys.argv[1], sys.argv[2], sys.argv[3]
wb = openpyxl.load_workbook(book)
for t in ('1-4.神戸販売分の倉庫移動', 'SAP 12.29（参照用）'):
    if t in wb.sheetnames:
        del wb[t]

F = 'Calibri'
th = Side(style='thin', color='BFBFBF'); BD = Border(left=th, right=th, top=th, bottom=th)
HF = PatternFill('solid', fgColor='305496'); TF = PatternFill('solid', fgColor='D9E1F2')
IN = PatternFill('solid', fgColor='FFF2CC'); MV = PatternFill('solid', fgColor='FCE4D6'); GR = PatternFill('solid', fgColor='EDEDED')
NUM = '#,##0;[Red]-#,##0'

# ---- SAP 12.29（参照用）：元データをそのまま
sp = wb.create_sheet('SAP 12.29（参照用）')
src = openpyxl.load_workbook(sap_path, data_only=True)['XTab DS_1']
last = 0
for r, row in enumerate(src.iter_rows(values_only=True), 1):
    for c, v in enumerate(row[:7], 1):
        cell = sp.cell(r, c, v); cell.font = Font(name=F, bold=(r == 1))
        if c >= 6 and r > 1: cell.number_format = NUM
    last = r
for c, w in zip('ABCDEFG', (16, 22, 52, 10, 12, 12, 14)): sp.column_dimensions[c].width = w
sp.freeze_panes = 'A2'
SAP = "'SAP 12.29（参照用）'!"
rng = lambda col: f'{SAP}${col}$2:${col}${last}'
sumif = lambda code_cell, loc: f'=SUMIFS({rng("F")},{rng("B")},{code_cell},{rng("D")},"{loc}")'

# ---- 神戸出荷数（MAPPA照合のJ列、ロジ単位）
mp = openpyxl.load_workbook(mappa_path, data_only=True)['照合（社内）']
kobe = {str(mp.cell(r, 2).value): (mp.cell(r, 10).value or 0) for r in range(5, 47)}
# 追加納品（12/17出荷・12/24出荷）
EXTRA = {'4515142545129': 4000, '4515142545136': 5400}
for j, q in EXTRA.items(): kobe[j] = kobe.get(j, 0) + q

s13 = wb['1-3.案件別の払出数量']
S13 = "'1-3.案件別の払出数量'!"
rows13 = [(r, s13.cell(r, 2).value, s13.cell(r, 3).value, s13.cell(r, 4).value, s13.cell(r, 5).value)
          for r in range(7, s13.max_row + 1) if s13.cell(r, 3).value and str(s13.cell(r, 3).value).startswith('CX2509')]

ws = wb.create_sheet('1-4.神戸販売分の倉庫移動', wb.sheetnames.index('1-3.案件別の払出数量') + 1)
cols = [('No.', 5), ('品目コード', 21), ('品目名', 34), ('入数', 6),
        ('SAP 12/29\nCX01 CX催事', 11), ('SAP 12/29\nDB00 DBS倉庫', 11), ('SAP 12/29\nZZ01 その他', 11),
        ('12月の払出\n(①＋②)\n1-3シート', 11), ('払出元', 12), ('12月払出後の\n払出元の残り', 12),
        ('神戸出荷数\n(SAP単位)', 11), ('神戸で\n払い出さない数\n(1-3シートN列)', 13),
        ('【入力】\n神戸の販売数\n(SPJ報告の単位)', 13), ('神戸で払い出す数\n(SAP単位)\n＝販売数×入数−払い出さない数', 15),
        ('【移動依頼】\nDB00→CX01\n移動が必要な数', 13), ('移動元の在庫\n(DB00)で足りるか', 12),
        ('次回に繰り越す\n払い出さない数', 12), ('(参考)出荷分が\n全部売れた場合の\n移動数', 13), ('注意', 44)]
ncol = len(cols)
for i, (_, w) in enumerate(cols, 1): ws.column_dimensions[CL(i)].width = w


def banner(r, text, size=10, bold=False, h=18):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
    c = ws.cell(r, 1, text); c.font = Font(name=F, size=size, bold=bold)
    c.alignment = Alignment(wrap_text=True, vertical='center'); ws.row_dimensions[r].height = h

banner(1, '神戸会場（12/16〜1/7）販売分の払出に必要な倉庫移動（DB00 DBS倉庫 → CX01 CX催事）', 14, True, 26)
banner(2, '手順：①12月の払出（1-3シートのG列・K列）を先に処理 → ②神戸の販売数が確定したら黄色の列に入力 → ③オレンジの列の数をDB00→CX01へ移動依頼 → ④「神戸で払い出す数」をCX01から払い出す。')
banner(3, '在庫はSAP 12/29（「SAP 12.29（参照用）」シート）を品目コード＋保管場所コードで参照。宿儺の指風お菓子はSAP上ZZ01 その他にあるため、ZZ01から払い出す（DB00→CX01の移動対象外）。')
banner(4, '販売数はSPJ報告の単位で入力（ポストカードはセット数、お菓子はセット数＝1セット10本）。入数を掛けてSAP単位にする。脱兎クリップのみはセット側（ポーチ入りクリップセット）の販売数が自動で入る。')
H = 6
for i, (h, _) in enumerate(cols, 1):
    c = ws.cell(H, i, h); c.font = Font(name=F, bold=True, color='FFFFFF'); c.border = BD
    c.fill = PatternFill('solid', fgColor={13: 'BF8F00', 15: 'C65911'}.get(i, '305496'))
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[H].height = 62

notes = {
 'CX2509JKSSKFINGER': 'SAP上ZZ01 その他にある。12月の払出3,630本の後の残り12,000本から神戸の販売分を払い出す（移動不要）。1セット＝10本。神戸納品500セット＝5,000本。販売数はセット数で入力（×10）。',
 'CX2509JKSDTPCHCLP2': 'JANなし。神戸ではポーチ入りクリップセットと同じ販売数を払い出す（販売数はセット側から自動）。',
 'CX2509JKSDTPCHCLP': '脱兎クリップのみ（CX2509JKSDTPCHCLP2）も同じ数を同時に払い出す。',
 'CX2509JKSIRG-GE17': '遠藤さん持ち込み1個を含めた販売数を入力（2個売れたら2）。',
 'CX2509JKSPOSC-KG5': 'ロジ・SPJはセット数、SAPは枚。販売数はセット数で入力（×5）。',
 'CX2509JKSBBDG-KG5': '神戸出荷数は初回700＋追加納品（12/17・12/24出荷 各2,000）。',
 'CX2509JKSBBDG-SJ9': '神戸出荷数は初回1,700＋追加納品（12/17・12/24出荷 各2,700）。',
 'CX2509JKSPOSC-SJ9': 'ロジ・SPJはセット数、SAPは枚。販売数はセット数で入力（×9）。',
}
r = H + 1; k = 1; clp_row = None
for r13, jan, code, name, pack in rows13:
    jan = str(jan); pk = pack or 1
    kb = 5000 if code == 'CX2509JKSSKFINGER' else (40 if code == 'CX2509JKSDTPCHCLP2' else (kobe.get(jan, 0) or 0) * pk)
    if not kb:
        continue
    snack = code == 'CX2509JKSSKFINGER'
    for i, x in enumerate([k, code, name, pk if pk > 1 else 1], 1): ws.cell(r, i, x)
    ws.cell(r, 5, sumif(f'$B{r}', 'CX01')); ws.cell(r, 6, sumif(f'$B{r}', 'DB00')); ws.cell(r, 7, sumif(f'$B{r}', 'ZZ01'))
    ws.cell(r, 8, f'={S13}O{r13}')
    ws.cell(r, 9, 'ZZ01 その他' if snack else 'CX01 CX催事')
    ws.cell(r, 10, f'=G{r}-H{r}' if snack else f'=E{r}-H{r}')
    ws.cell(r, 11, kb)
    ws.cell(r, 12, f'={S13}N{r13}')
    if code == 'CX2509JKSDTPCHCLP2' and clp_row:
        ws.cell(r, 13, f'=IF(M{clp_row}="","",M{clp_row})')
    if code == 'CX2509JKSDTPCHCLP':
        clp_row = r
    ws.cell(r, 14, f'=IF(M{r}="","",MAX(0,M{r}*D{r}-L{r}))')
    if snack:
        ws.cell(r, 15, '移動なし'); ws.cell(r, 16, f'=IF(N{r}="","",IF(N{r}>J{r},"ZZ01不足","OK"))')
    else:
        ws.cell(r, 15, f'=IF(N{r}="","",MAX(0,N{r}-J{r}))')
        ws.cell(r, 16, f'=IF(O{r}="","",IF(O{r}>F{r},"DB00不足","OK"))')
    ws.cell(r, 17, f'=IF(M{r}="","",MAX(0,L{r}-M{r}*D{r}))')
    ws.cell(r, 18, f'=MAX(0,K{r}-L{r}-J{r})' if not snack else 0)
    ws.cell(r, 19, notes.get(code, ''))
    for cc in range(1, ncol + 1):
        cell = ws.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if cc in (4, 5, 6, 7, 8, 10, 11, 12, 13, 14, 15, 17, 18): cell.number_format = NUM
        if cc == 19: cell.alignment = Alignment(wrap_text=True, vertical='top')
    ws.cell(r, 13).fill = GR if code == 'CX2509JKSDTPCHCLP2' else IN
    ws.cell(r, 15).fill = MV; ws.cell(r, 15).font = Font(name=F, bold=True)
    if code in notes and len(notes[code]) > 40: ws.row_dimensions[r].height = 30
    r += 1; k += 1
end = r - 1
ws.cell(r, 3, '合計').font = Font(name=F, bold=True)
for cc in (8, 11, 14, 15, 17, 18):
    L = CL(cc); ws.cell(r, cc, f'=SUM({L}{H+1}:{L}{end})').number_format = NUM
for cc in range(1, ncol + 1):
    ws.cell(r, cc).fill = TF; ws.cell(r, cc).border = BD; ws.cell(r, cc).font = Font(name=F, bold=True)
banner(r + 2, '※「次回に繰り越す払い出さない数」：神戸の販売数（SAP単位）が「払い出さない数」より少ない品目は、残りを次の払出（返送後の検品差異など）で払い出さないようにする。')
banner(r + 3, '※12月の払出を処理する前に別の払出が入ると、CX01の残りが変わる。移動依頼の前にSAPの最新データで「12月払出後の払出元の残り」を確認する。')
ws.freeze_panes = f'D{H+1}'
ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True

# ---- 注意事項シートに案内を追加
w0 = wb['0.はじめに・注意事項']
already = any(w0.cell(x, 2).value == '1-4.神戸販売分の倉庫移動' for x in range(1, w0.max_row + 1))
for rr in ([] if already else range(1, w0.max_row + 1)):
    if w0.cell(rr, 2).value == '1-3.案件別の払出数量':
        w0.insert_rows(rr + 1)
        w0.cell(rr + 1, 2, '1-4.神戸販売分の倉庫移動').font = Font(name=F, bold=True)
        w0.cell(rr + 1, 3, '神戸の販売数を入力すると、DB00 DBS倉庫→CX01 CX催事へ移動が必要な数と、払い出す数が出る（SAP 12/29基準）。').font = Font(name=F)
        for cc in (2, 3):
            w0.cell(rr + 1, cc).border = BD; w0.cell(rr + 1, cc).alignment = Alignment(wrap_text=True, vertical='top')
        w0.row_dimensions[rr + 1].height = 30
        break
wb.save(book)
print('rows', end - H, wb.sheetnames)
