"""まとめ資料に「★神戸販売分 処理帳票」を作る（正規の流れ）。

流れ：①販売数確定 → ②販売数の払出数チェック → ③SAPとロジの差異チェック → ④最終払出数 → ⑤倉庫移動 → ⑥払出（神戸案件）
使い方: python3 kobe_flow_sheet.py <まとめ資料.xlsx> <販売管理(神戸日報).xlsx>
前提：「1-3.案件別の払出数量」「1-5.神戸会場 納品記録」「SAP 12.29（参照用）」があること。
"""
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter as CL, column_index_from_string as C

book, daily = sys.argv[1], sys.argv[2]
TITLE = '★神戸販売分 処理帳票'
wb = openpyxl.load_workbook(book)
for t in (TITLE, '★実行手順（神戸12月23日時点）'):
    if t in wb.sheetnames:
        del wb[t]

kd = openpyxl.load_workbook(daily, read_only=True, data_only=True)['26.12.25神戸-1 12月(23日まで) 販売日報']
sales = {str(r[C('E') - 1]): (r[C('AJ') - 1] or 0) for r in kd.iter_rows(min_row=9, max_row=60, values_only=True) if r[C('E') - 1]}

sp = wb['SAP 12.29（参照用）']; last = sp.max_row
SAP = "'SAP 12.29（参照用）'!"
rng = lambda col: f'{SAP}${col}$2:${col}${last}'
s13 = wb['1-3.案件別の払出数量']; S13 = "'1-3.案件別の払出数量'!"
s15 = wb['1-5.神戸会場 納品記録']; S15 = "'1-5.神戸会場 納品記録'!"
tot15 = None
for c in range(1, s15.max_column + 1):
    if str(s15.cell(5, c).value or '').startswith('納品 合計'):
        tot15 = CL(c)
items = [(r, str(s13.cell(r, 2).value), s13.cell(r, 3).value, s13.cell(r, 4).value, s13.cell(r, 5).value or 1)
         for r in range(7, s13.max_row + 1) if s13.cell(r, 3).value and str(s13.cell(r, 3).value).startswith('CX2509')]

F = 'Calibri'
th = Side(style='thin', color='A6A6A6'); BD = Border(left=th, right=th, top=th, bottom=th)
groups = [  # (グループ名, 色, [(見出し, 幅)])
 ('品目', '305496', [('No.', 5), ('品目コード', 21), ('品目名', 34), ('入数', 6)]),
 ('① 販売数確定', '2F75B5', [('神戸納品数\n(SPJの単位)\n1-5シート', 11), ('【入力】\n確定販売数\n(SPJの単位)', 12)]),
 ('② 販売数の払出数チェック', '548235', [('販売数\n(SAP単位)\n＝販売数×入数', 12), ('チェック\n販売数≦納品数', 11)]),
 ('③ SAPとロジの差異チェック', 'BF8F00', [('SAP 12/29\n合算', 11), ('12月の払出\n案件①(済)\n＋案件②', 12), ('SAP\n(12月払出後)', 11),
                                       ('ロジ 12/8\n(SAP単位)', 11), ('差異\nロジ−SAP', 10), ('判定', 20), ('1-3シート\nN列と一致', 9)]),
 ('④ 最終払出数', '7030A0', [('最終払出数\n(神戸販売分)\n＝販売数−差異', 13), ('次回に繰り越す\n差異', 11)]),
 ('⑤ 倉庫移動（払出の前に必ず）', 'C65911', [('払出元', 11), ('払出元の\n今の在庫\n(案件①払出後)', 12), ('神戸案件で\n払い出す合計\n＝案件②12月分＋④', 13),
                                          ('倉庫移動数\nDB00→CX01', 12), ('DB00で\n足りるか', 9)]),
 ('⑥ 払出（神戸案件）', '375623', [('【払出】\n神戸案件の\n最終払出数', 13), ('払出後の\nSAP残在庫\n(合算)', 12)]),
 ('', '305496', [('注意', 44)]),
]
cols = [c for _, _, cs in groups for c in cs]; ncol = len(cols)
for i, (_, w) in enumerate(cols, 1): ws_w = w
ws = wb.create_sheet(TITLE, 1)
for i, (_, w) in enumerate(cols, 1): ws.column_dimensions[CL(i)].width = w


def banner(r, text, size=10, bold=False, color='000000', h=18):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
    c = ws.cell(r, 1, text); c.font = Font(name=F, size=size, bold=bold, color=color)
    c.alignment = Alignment(wrap_text=True, vertical='center'); ws.row_dimensions[r].height = h

banner(1, '★神戸会場（12/16〜1/7）販売分 処理帳票', 14, True, h=26)
banner(2, '流れ：①販売数確定 → ②販売数の払出数チェック → ③SAPとロジの差異チェック → ④最終払出数 → ⑤倉庫移動（DB00→CX01、払出の前に必ず）→ ⑥払出（神戸案件）', 11, True, '375623', 20)
banner(3, '①の確定販売数は、いまは12/16〜12/23の販売数（神戸日報AJ列）を仮に入れている。1/7の最終日報が出たら、確定販売数（会期全体）に書き換えると④〜⑥が自動で変わる。'
          '案件①差異分（1-3シートG列）は払出済み。宿儺の指風お菓子はSAP上ZZ01 その他にあるので、倉庫移動なしでZZ01から払い出す。', 10, h=32)
banner(4, '③の差異：ロジ（12/8）−SAP（12/29合算から12月の払出を引いた数）。プラス＝ロジが多い → SAPを減らさないよう販売数から差し引く。マイナス＝ロジが少ない → 追加で払い出す。'
          'お菓子はJLD保管・脱兎クリップのみはJANなしでロジ対象外のため、差異0として扱う。', 10, h=32)
G = 6; H = 7
c0 = 1
for name, color, cs in groups:
    if name:
        ws.merge_cells(start_row=G, start_column=c0, end_row=G, end_column=c0 + len(cs) - 1)
    c = ws.cell(G, c0, name); c.font = Font(name=F, bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=color)
    c.alignment = Alignment(horizontal='center', vertical='center')
    for i, (h, _) in enumerate(cs):
        cc = ws.cell(H, c0 + i, h); cc.font = Font(name=F, bold=True, color='FFFFFF'); cc.fill = PatternFill('solid', fgColor=color)
        cc.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); cc.border = BD
        ws.cell(G, c0 + i).fill = PatternFill('solid', fgColor=color); ws.cell(G, c0 + i).border = BD
    c0 += len(cs)
ws.row_dimensions[G].height = 22; ws.row_dimensions[H].height = 60

light = {5: 'DDEBF7', 6: 'FFF2CC', 7: 'E2EFDA', 8: 'E2EFDA', 13: 'FFF2CC', 14: 'FFF2CC', 15: 'FFF2CC', 16: 'E4DFEC', 17: 'E4DFEC',
         20: 'FCE4D6', 21: 'FCE4D6', 22: 'FCE4D6', 23: 'E2EFDA', 24: 'EDEDED'}
notes = {
 'CX2509JKSSKFINGER': '1セット＝10本。神戸納品500セット＝5,000本。ZZ01 その他から払い出す（倉庫移動なし）。',
 'CX2509JKSDTPCHCLP2': 'JANなし。ポーチ入りクリップセットと同じ販売数を払い出す（販売数は自動）。',
 'CX2509JKSDTPCHCLP': '脱兎クリップのみ（CX2509JKSDTPCHCLP2）も同じ販売数を同時に払い出す。',
 'CX2509JKSIRG-GE17': '販売数は遠藤さん持ち込み1個を含む（納品数1より多くてよい）。差異はロジ1＋持ち込み1でSAP2と一致として計算。',
 'CX2509JKSPOSC-KG5': '販売数はセット数（×5枚）。', 'CX2509JKSPOSC-SJ9': '販売数はセット数（×9枚）。',
 'CX2509JKSBBDG-KG5': '納品は初回700＋追加2,000×2（12/17・12/24出荷）。', 'CX2509JKSBBDG-SJ9': '納品は初回1,700＋追加2,700×2（12/17・12/24出荷）。',
}
r = H + 1; k = 1; clp_row = None
for r13, jan, code, name, pk in items:
    snack = code == 'CX2509JKSSKFINGER'; clip2 = code == 'CX2509JKSDTPCHCLP2'
    if snack: pk = 10
    for i, x in enumerate([k, code, name, pk], 1): ws.cell(r, i, x)
    # ① 販売数確定
    jan_for = '4515142545235' if clip2 else jan
    ws.cell(r, 5, f'=SUMIFS({S15}${tot15}:${tot15},{S15}$B:$B,"{jan_for}")' if tot15 else 0)
    if clip2 and clp_row:
        ws.cell(r, 6, f'=F{clp_row}')
    else:
        ws.cell(r, 6, sales.get(jan, 0))
    if code == 'CX2509JKSDTPCHCLP': clp_row = r
    # ② 払出数チェック
    ws.cell(r, 7, f'=F{r}*D{r}')
    ws.cell(r, 8, f'=IF(F{r}<=E{r},"OK","販売数が納品数より多い")' if code != 'CX2509JKSIRG-GE17' else f'=IF(F{r}<=E{r}+1,"OK","販売数が納品数より多い")')
    # ③ 差異チェック
    ws.cell(r, 9, f'=SUMIFS({rng("F")},{rng("B")},$B{r})')
    ws.cell(r, 10, f'={S13}G{r13}+{S13}K{r13}')
    ws.cell(r, 11, f'=I{r}-J{r}')
    if snack or clip2:
        ws.cell(r, 12, '（ロジ対象外）'); ws.cell(r, 13, 0)
    else:
        ws.cell(r, 12, f'={S13}Q{r13}')
        # 夏油#17：ロジに無い1個は遠藤さん持ち込み（実物あり）なので差異に足す
        ws.cell(r, 13, f'=L{r}+1-K{r}' if code == 'CX2509JKSIRG-GE17' else f'=L{r}-K{r}')
    ws.cell(r, 14, f'=IF(M{r}>0,"ロジが多い→販売数から差し引く",IF(M{r}<0,"ロジが少ない→追加で払出","一致"))')
    ws.cell(r, 15, 'ー' if (snack or clip2) else f'=IF(M{r}={S13}N{r13},"○","×")')
    # ④ 最終払出数
    ws.cell(r, 16, f'=MAX(0,G{r}-M{r})')
    ws.cell(r, 17, f'=MAX(0,M{r}-G{r})')
    # ⑤ 倉庫移動
    ws.cell(r, 18, 'ZZ01 その他' if snack else 'CX01 CX催事')
    loc = 'ZZ01' if snack else 'CX01'
    ws.cell(r, 19, f'=SUMIFS({rng("F")},{rng("B")},$B{r},{rng("D")},"{loc}")-{S13}G{r13}')
    ws.cell(r, 20, f'={S13}K{r13}+P{r}')
    if snack:
        ws.cell(r, 21, '移動なし'); ws.cell(r, 22, f'=IF(T{r}>S{r},"ZZ01不足","OK")')
    else:
        ws.cell(r, 21, f'=MAX(0,T{r}-S{r})')
        ws.cell(r, 22, f'=IF(U{r}>SUMIFS({rng("F")},{rng("B")},$B{r},{rng("D")},"DB00"),"DB00不足","OK")')
    # ⑥ 払出
    ws.cell(r, 23, f'=T{r}')
    ws.cell(r, 24, f'=I{r}-{S13}G{r13}-W{r}')
    ws.cell(r, 25, notes.get(code, ''))
    for cc in range(1, ncol + 1):
        cell = ws.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if cc in light: cell.fill = PatternFill('solid', fgColor=light[cc])
        if cc in (4, 5, 6, 7, 9, 10, 11, 12, 13, 16, 17, 19, 20, 21, 23, 24): cell.number_format = '#,##0;[Red]-#,##0'
        if cc in (8, 14, 15, 22): cell.alignment = Alignment(horizontal='center', wrap_text=True)
        if cc == 25: cell.alignment = Alignment(wrap_text=True, vertical='top')
    for cc in (6, 16, 21, 23): ws.cell(r, cc).font = Font(name=F, bold=True)
    ws.cell(r, 6).fill = PatternFill('solid', fgColor='EDEDED' if clip2 else 'FFE699')
    r += 1; k += 1
end = r - 1
ws.cell(r, 3, '合計').font = Font(name=F, bold=True)
for cc in (5, 6, 7, 9, 10, 11, 13, 16, 17, 20, 21, 23, 24):
    L = CL(cc); ws.cell(r, cc, f'=SUM({L}{H+1}:{L}{end})').number_format = '#,##0'
for cc in range(1, ncol + 1):
    ws.cell(r, cc).fill = PatternFill('solid', fgColor='D9E1F2'); ws.cell(r, cc).border = BD; ws.cell(r, cc).font = Font(name=F, bold=True)
banner(r + 2, '※②のチェックが「販売数が納品数より多い」、③の「1-3シートN列と一致」が×、⑤の「DB00で足りるか」が不足 のときは、処理を止めて確認する。', 10, True, 'C00000')
banner(r + 3, '※「次回に繰り越す差異」がある品目は、次の払出（返送後の検品差異など）でその数を払い出さない。　※倉庫移動はSAPの最新データで払出元の在庫を確認してから依頼する。', 10)
banner(r + 4, '出典：SAP 12/29、ロジ 12/8（ロジザード）、神戸 出荷指示（12/11・12/17・12/24出荷）、神戸 販売日報（12/16〜12/23）、まとめ資料1-3シート。', 9)
ws.freeze_panes = f'D{H+1}'
ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.active = 1
# 注意事項シートの案内
w0 = wb['0.はじめに・注意事項']
w0.cell(2, 1).value = ('★神戸販売分は「★神戸販売分 処理帳票」の流れで処理する（①販売数確定→②払出数チェック→③SAPとロジの差異チェック→④最終払出数→⑤倉庫移動→⑥払出）。'
                       '案件①差異分（1-3シートG列）は払出済み。1.シートのQ列・T列は参考。')
wb.save(book)
print('rows', end - H, wb.sheetnames[:3])
