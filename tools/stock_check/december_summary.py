"""呪術廻戦展 12月払出まとめ資料（状況シート①②③＋まとめ・注意事項・清算）を作る。"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.workbook.properties import CalcProperties
from openpyxl.utils import get_column_letter as CL

BASE = '/home/user/Antigravity-test/tools/stock_check/logi_diff_list_1208.py'
src = open(BASE, encoding='utf-8').read().replace("wb.save(out); print(out,", "print('build',")
g = {}
exec(compile(src, BASE, 'exec'), g)
wb, items, name, sap = g['wb'], g['items'], g['name'], g['sap']
U = g['U']

# 12/8 SAP 倉庫別
byloc = {}
for r in openpyxl.load_workbook(U + '88834c5d-12.8SAP___.xlsx', read_only=True, data_only=True)['XTab DS_1'].iter_rows(min_row=2, values_only=True):
    if r[1]:
        byloc.setdefault(r[1], {})[r[3]] = byloc.setdefault(r[1], {}).get(r[3], 0) + (r[5] or 0)
# 清算（差異ファイル）
dws = openpyxl.load_workbook(U + '130c8dc6-____________2____________.xlsx', data_only=True).worksheets[0]
drow = {str(r[0]): r for r in dws.iter_rows(min_row=6, values_only=True) if r[0]}

F = 'Calibri'
th = Side(style='thin', color='BFBFBF'); BD = Border(left=th, right=th, top=th, bottom=th)
HF = PatternFill('solid', fgColor='305496'); GF = PatternFill('solid', fgColor='8EA9DB')
OK = PatternFill('solid', fgColor='E2EFDA'); WAIT = PatternFill('solid', fgColor='FFF2CC'); NG = PatternFill('solid', fgColor='FCE4D6')
TF = PatternFill('solid', fgColor='D9E1F2')
NUM = '#,##0;[Red]-#,##0'
wrap = Alignment(wrap_text=True, vertical='top')


def head(ws, row, hdrs, widths, fills=None):
    for i, (h, w) in enumerate(zip(hdrs, widths), 1):
        c = ws.cell(row, i, h); c.font = Font(name=F, bold=True, color='FFFFFF'); c.fill = (fills or {}).get(i, HF); c.border = BD
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    import math as _m
    lines = max(sum(max(1, _m.ceil(len(part) * 2.0 / max(w - 1, 1))) for part in str(h).split('\n')) for h, w in zip(hdrs, widths))
    ws.row_dimensions[row].height = max(30, lines * 14 + 4)


def txt(ws, r, c, t, bold=False, size=10, color='000000', fill=None):
    cell = ws.cell(r, c, t); cell.font = Font(name=F, bold=bold, size=size, color=color); cell.alignment = wrap
    if fill: cell.fill = fill
    return cell

# ------------------------------------------------------------------ 1.12月払出まとめ
ws = wb.create_sheet('1.12月払出まとめ', 0)
txt(ws, 1, 1, '呪術廻戦展（懐玉・玉折／渋谷事変） 12月にSAPで払い出す数量のまとめ', True, 14)
txt(ws, 2, 1, '数量はすべてSAPの単位（ポストカードは「枚」、宿儺の指風お菓子は「個」）。基準データ：SAP 12/8、ロジ（DBS倉庫）12/8、清算データ、数量差異確認ファイル（札幌・石川・仙台）。')
txt(ws, 4, 1, '紫の列＝SPJ様への検品差異の清算（③検品差異−④実物あり。SAPの払出数Q列とは別物：Q列には梅田・仙台の払出漏れやロジ調整が入り、SAPが既に少ない品目は払い出さないが清算はする）。清算額は「2.検品差異の清算」・SPJ様向け清算資料と同じ。')
txt(ws, 3, 1, 'ロジとSAPは完全に一致させる：ロジが少ない分はSAPから払い出す（⑦）、ロジが多い分はSAPから減らさない（12月の差異払出を止める⑤→神戸の販売分から払い出さない）。緑＝12月に払い出す／オレンジ＝神戸の販売分を払い出すときに差し引く数。')
H = 5
hd = ['No.', 'JAN', '品目コード', '品目名', '入数', 'SAP 12/8\n合算', 'SAP 12/8\nCX催事', 'SAP 12/8\nDBS倉庫', 'SAP 12/8\nその他',
      '①梅田の\n払出漏れ', '②仙台の\n払出漏れ', '②´海外出荷\nデータの訂正\n（担当営業）', '③検品差異\n（差異表）', '④差異のうち\n払い出さない\n（実物あり）', '⑤差異のうち\n払い出さない\n（SAP調整）',
      '⑥検品差異の\n払出数\n＝③−④−⑤', '【確定】\n12月の払出数 合計\n＝①＋②＋②´＋⑥＋⑦', '払出元\n（保管場所）', '払出後の\nSAP見込み',
      '⑦ロジに合わせる\n追加払出\n（ロジが少ない分）', '【神戸】\n販売分から\n払い出さない数\n（ロジが多い分）', 'ロジ 12/8\n（SAP単位）', '内容・注意']
fills = {17: PatternFill('solid', fgColor='548235'), 20: PatternFill('solid', fgColor='548235'), 21: PatternFill('solid', fgColor='C65911')}
head(ws, H, hd, [5, 15, 20, 36, 6, 11, 10, 10, 9, 10, 10, 11, 10, 11, 11, 11, 12, 11, 11, 12, 12, 11, 52], fills)

pack = {'CX2509JKSPOSC-KG5': 5, 'CX2509JKSPOSC-SJ9': 9, 'CX2509JKSSKFINGER': 10}
umeda = {'CX2509JKSSKFINGER': 3600, 'CX2509JKSPOSC-KG5': 4528, 'CX2509JKSPOSC-SJ9': 10480}
sendai = {'CX2509JKSDTPCHCLP2': 128}
kaigai = {'CX2509JKSBMCPA-SJ5': 100}
keep_real = {'CX2509JKSIRG-GO15': 1, 'CX2509JKSIRG-GO17': 1, 'CX2509JKSIRG-GE17': 2}
pending_units = {'CX2509JKSPOSC-KG5', 'CX2509JKSPOSC-SJ9'}
notes = {
 'CX2509JKSSKFINGER': '梅田（9月）で4,000個を400個しか減らしていない分3,600＋検品差異3セット(30個)。合計3,630個を「その他(ZZ01)」から払い出すとSAPは12,000個（＝11月追加納品分・JLD保管）。差異は清算の6セットではなく差異表の3セット（東京差異3セットが二重のため）。神戸の販売分（12/11出荷500個）は別途通常どおり払い出す。',
 'CX2509JKSPOSC-KG5': '梅田でセット数のまま払い出し×5を掛けていない分4,528枚＋検品差異3セット(15枚)＋ロジ（1,659セット＝8,295枚）に合わせる12枚。',
 'CX2509JKSPOSC-SJ9': '梅田で×9を掛けていない分10,480枚。ロジ（2,878セット＝25,902枚）の方が20枚多いため、検品差異1セット(9枚)は払い出さず、神戸の販売分から11枚を払い出さない。',
 'CX2509JKSDTPCHCLP2': '仙台（10月）でセット側（ポーチ入りクリップセット）128だけ払い出し、クリップのみ128が漏れ。払い出すとセット側と同じ40になる。神戸でもセット側と必ず同じ数を同時に払い出す。JANなし・ロジ対象外。',
 'CX2509JKSDTPCHCLP': '神戸に40個すべて引当済み。神戸で売れた数と同じ数を「脱兎クリップのみ」からも払い出す。',
 'CX2509JKSIRG-GO15': '差異表では1個不足だが、札幌の売れ残りがDBSに戻っておりロジに1個ある → 払い出さない。清算からも除外。',
 'CX2509JKSIRG-GO17': '同上（ロジに1個・神戸に引当済み）→ 払い出さない。清算からも除外。',
 'CX2509JKSIRG-GE17': '【例外】ロジ1・SAP2だが、ロジに無い1個は遠藤さんが持っていて神戸で販売する。今SAPを減らすと神戸で売れた時に二重になるため払い出さない。神戸の販売分（ロジ分＋持ち込み分）を払い出すとロジ・SAPとも0で一致。清算からも除外。',
 'CX2509JKSIRG-GE11': 'ロジ19に合わせて3を払い出す。SAP22／ロジ19／清算28で一致しない原因（11/6までSAP「その他」に9個あった件）は別途確認。',
 'CX2509JKSBMCPA-SJ5': '海外出荷（11/17）の出荷データが100個誤って記載されていた（担当営業に相談して訂正＝SAPで100払出）。実際の差は9個（ロジが清算の理論在庫より9少ない）。SAPは東京差異16の二重払出で少ないため、訂正後はSAPがロジより7少ない → 12月の検品差異2を払い出さず、神戸の販売分から5を払い出さない。',
 'CX2509JKSBMCPA-KG5': '検品差異94は清算（SPJへ請求）するが、SAPは東京差異381の二重払出で既に少ないため払い出さない。さらに神戸の販売分から284を払い出さない。',
 'CX2509JKSBBDG-SJ9': '検品差異69は清算するが、SAPは東京差異1,007の二重払出で少ないため払い出さない。神戸の販売分から932を払い出さない（神戸出荷1,700）。',
 'CX2509JKSBBDG-KG5': 'SAPが東京差異283＋3会場で実物が多かった151の分少ない。神戸の販売分から421を払い出さない（神戸出荷700）。',
 'CX2509JKSBSTK-KG5': '検品差異1は払い出さない（SAP調整）。神戸の販売分から58を払い出さない。',
 'CX2509JKSBSTK-SJ9': '神戸の販売分から72を払い出さない（東京差異71＋3会場で実物が1多い）。',
 'CX2509JKSMPOSCKV': '東京差異7の二重払出分。神戸の販売分から4を払い出さない。',
}
rowmap = {}
r = H + 1; k = 1
rows_all = list(items) + [dict(jan='なし', code='CX2509JKSDTPCHCLP2', name=name.get('CX2509JKSDTPCHCLP2'), sap=sap.get('CX2509JKSDTPCHCLP2', 0),
                               more=0, dec=0, logi=None, p=1, U=0)]
for it in rows_all:
    c = it['code']; p = pack.get(c, 1)
    dec = it['dec']; logi = it['logi']
    planned_full = umeda.get(c, 0) + sendai.get(c, 0) + kaigai.get(c, 0) + dec
    kr = keep_real.get(c, 0) * p
    if logi is None and c not in ('CX2509JKSSKFINGER', 'CX2509JKSDTPCHCLP2'): logi = 0
    if c in ('CX2509JKSSKFINGER', 'CX2509JKSDTPCHCLP2') or c in keep_real:
        stop = 0; nokobe = 0; add = 0
    else:
        gap = logi - (it['sap'] - planned_full)
        stop = min(gap, dec) if gap > 0 else 0
        nokobe = gap - stop if gap > 0 else 0
        add = -gap if gap < 0 else 0
    if c in keep_real: stop = 0
    loc = byloc.get(c, {})
    vals = [k, it['jan'], c, it['name'], p if p > 1 else '', it['sap'], loc.get('CX01', 0), loc.get('DB00', 0), loc.get('ZZ01', 0),
            umeda.get(c, 0), sendai.get(c, 0), kaigai.get(c, 0), dec, kr, stop]
    for i, x in enumerate(vals, 1): ws.cell(r, i, x)
    ws.cell(r, 16, f'=M{r}-N{r}-O{r}')
    ws.cell(r, 17, f'=J{r}+K{r}+L{r}+P{r}+T{r}')
    src_loc = 'その他(ZZ01)' if c == 'CX2509JKSSKFINGER' else ('CX催事(CX01)')
    ws.cell(r, 18, src_loc)
    ws.cell(r, 19, f'=F{r}-Q{r}')
    ws.cell(r, 20, add); ws.cell(r, 21, nokobe)
    if logi is None and c in ('CX2509JKSSKFINGER', 'CX2509JKSDTPCHCLP2'):
        ws.cell(r, 22, '（ロジ対象外）')
    else:
        ws.cell(r, 22, 0 if logi is None else logi)
    note = notes.get(c, '')
    if not note:
        bits = []
        if dec: bits.append(f'札幌・石川・仙台の検品差異{dec}を払い出す。' if stop == 0 else f'検品差異{dec}のうち{stop}は払い出さない（SAPが既に少ない）。')
        if add: bits.append(f'ロジがSAPより{add}少ない（破損・サンプル等の記録漏れか）→ ロジに合わせて{add}を払い出す。')
        if nokobe: bits.append(f'神戸の販売分から{nokobe}を払い出さない（東京差異の二重払出分など）。')
        note = ''.join(bits) or '12月の払出なし。'
    ws.cell(r, 23, note)
    for cc in range(1, 24):
        cell = ws.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if 5 <= cc <= 22 and cc != 18: cell.number_format = NUM
        if cc == 23: cell.alignment = wrap
    ws.cell(r, 17).fill = OK; ws.cell(r, 17).font = Font(name=F, bold=True)
    ws.cell(r, 20).fill = OK; ws.cell(r, 21).fill = NG
    if c in keep_real: ws.cell(r, 14).fill = OK
    if c in kaigai: ws.cell(r, 12).fill = OK
    rowmap[c] = r
    r += 1; k += 1
end = r - 1
txt(ws, r, 4, '合計', True)
for cc in list(range(6, 18)) + [19, 20, 21]:
    L = ws.cell(H, cc).column_letter
    ws.cell(r, cc, f'=SUM({L}{H+1}:{L}{end})').number_format = NUM
for cc in range(1, 24): ws.cell(r, cc).fill = TF; ws.cell(r, cc).border = BD; ws.cell(r, cc).font = Font(name=F, bold=True)
# ---- SPJ清算の列（③検品差異 − ④実物あり、入数のある品目はセット数に戻す）
price = {str(rw[0]): rw[3] for rw in dws.iter_rows(min_row=6, values_only=True) if rw[0]}
SPF = PatternFill('solid', fgColor='7030A0')
for i, (h, w) in enumerate([('【SPJ清算】\n清算数\n＝(③−④)÷入数', 13), ('上代\n(税込)', 9), ('卸値(税込)\n上代×67%', 11), ('【SPJ清算】\n清算額(税込)', 13)], 24):
    c = ws.cell(H, i, h); c.font = Font(name=F, bold=True, color='FFFFFF'); c.fill = SPF; c.border = BD
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.column_dimensions[c.column_letter].width = w
for rr in range(H + 1, end + 1):
    jan = str(ws.cell(rr, 2).value)
    pk = ws.cell(rr, 5).value or 1
    ws.cell(rr, 24, f'=IF(M{rr}-N{rr}>0,(M{rr}-N{rr})/{pk},0)')
    ws.cell(rr, 25, price.get(jan) or 0)
    ws.cell(rr, 26, f'=Y{rr}*0.67')
    ws.cell(rr, 27, f'=ROUND(Z{rr}*X{rr},0)')
    for cc in range(24, 28):
        cell = ws.cell(rr, cc); cell.border = BD; cell.font = Font(name=F); cell.number_format = NUM
    ws.cell(rr, 24).font = Font(name=F, bold=True); ws.cell(rr, 27).font = Font(name=F, bold=True)
for cc in range(24, 28):
    ws.cell(end + 1, cc).fill = TF; ws.cell(end + 1, cc).border = BD; ws.cell(end + 1, cc).font = Font(name=F, bold=True)
ws.cell(end + 1, 24, f'=SUM(X{H+1}:X{end})').number_format = NUM
ws.cell(end + 1, 27, f'=SUM(AA{H+1}:AA{end})').number_format = NUM
ws.freeze_panes = f'E{H+1}'; ws.auto_filter.ref = f'A{H}:AA{end}'

# ------------------------------------------------------------------ 3.実施後も残る差異
import csv
hik = {}
for rr in list(csv.reader(open(U + 'f4bfe9a2-12.8_______.csv', encoding='cp932')))[1:]:
    if len(rr) > 8: hik[rr[3]] = int(rr[8])
w3 = wb.create_sheet('1-2.実施後も残る差異', 1)
S1 = "'1.12月払出まとめ'!"
txt(w3, 1, 1, '「1.12月払出まとめ」のQ列を払い出し、神戸の販売数からU列の数を払い出さなかった後の ロジとSAPの差（確認用）', True, 14)
txt(w3, 2, 1, '実施後の差 ＝ ロジ12/8 −（SAP12/8 − Q列）− U列。マイナス＝SAPの方が多い（実物が少ない）。プラス＝実物の方が多い。数式は1.シートを参照しているので、1.シートを直すと自動で変わる。')
txt(w3, 3, 1, '前提：神戸の販売数がU列の数以上あること（足りない場合は残りを次の払出に繰り越す。右側の「神戸への出荷数」と比べて確認）。黄色セルに対応方針を記入してください。')
hd3 = ['No.', '品目コード', '品目名', 'SAP 12/8', 'Q列\n12月の確定払出', 'Q列払出後の\nSAP', 'ロジ 12/8\n（SAP単位）', 'U列\n神戸で払い出さない数', '実施後の差\n(ロジ−SAP)', '神戸への出荷数\n（ロジ引当）', '内容・推定原因', '対応方針（記入）']
head(w3, H, hd3, [5, 20, 38, 11, 12, 12, 11, 13, 11, 13, 60, 30])
why = {
 'CX2509JKSPOSC-KG5': 'ポストカードの単位（SAPの枚数とロジのセット数の混在。指摘済み）を整理してから確定。ロジが12枚少ない。',
 'CX2509JKSPOSC-SJ9': '同上。ロジが20枚多い。',
 'CX2509JKSIRG-GE11': 'SAP22／ロジ19／清算28で一致しない。11/6までSAP「その他(ZZ01)」に9個あった件を確認。',
 'CX2509JKSMUSICBOX': '清算13／SAP12／ロジ10。破損・サンプル等の記録漏れか。',
 'CX2509JKSIRG-GE17': '例外：ロジの1個＋遠藤さん持ち込み1個＝SAP2個。神戸で売れた時に2個とも払い出せばロジ・SAPとも0になる。',
}
r = H + 1; k = 1
for it in rows_all:
    c = it['code']; rr = rowmap[c]
    if c in ('CX2509JKSSKFINGER', 'CX2509JKSDTPCHCLP2'): continue
    q = ws.cell(rr, 17).value  # 数式なのでPythonで再計算する
    lg = ws.cell(rr, 22).value
    sap_ = ws.cell(rr, 6).value
    qv = ws.cell(rr, 10).value + ws.cell(rr, 11).value + ws.cell(rr, 12).value + (ws.cell(rr, 13).value - ws.cell(rr, 14).value - ws.cell(rr, 15).value) + ws.cell(rr, 20).value
    uv = ws.cell(rr, 21).value
    gap = (lg or 0) - (sap_ - qv) - uv
    if gap == 0 and c not in why: continue
    if c in ('CX2509JKSPOSC-KG5','CX2509JKSPOSC-SJ9','CX2509JKSIRG-GE11','CX2509JKSMUSICBOX') and gap == 0: continue
    vals = [k, c, it['name']]
    for i, x in enumerate(vals, 1): w3.cell(r, i, x)
    w3.cell(r, 4, f'={S1}F{rr}'); w3.cell(r, 5, f'={S1}Q{rr}'); w3.cell(r, 6, f'=D{r}-E{r}')
    w3.cell(r, 7, f'={S1}V{rr}'); w3.cell(r, 8, f'={S1}U{rr}'); w3.cell(r, 9, f'=G{r}-F{r}-H{r}')
    w3.cell(r, 10, hik.get(c, 0))
    w3.cell(r, 11, why.get(c, 'ロジがSAPより少ない（破損・サンプル・不良の記録漏れか）。追加で払い出すかを決める。'))
    for cc in range(1, 13):
        cell = w3.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if 4 <= cc <= 10: cell.number_format = NUM
        if cc == 11: cell.alignment = wrap
    w3.cell(r, 9).font = Font(name=F, bold=True); w3.cell(r, 9).fill = NG if gap < 0 else WAIT
    if c == 'CX2509JKSIRG-GE17': w3.cell(r, 9).fill = OK
    w3.cell(r, 12).fill = WAIT
    r += 1; k += 1
e3 = r - 1
txt(w3, r, 3, '合計', True)
w3.cell(r, 9, f'=SUM(I{H+1}:I{e3})').number_format = NUM
for cc in range(1, 13): w3.cell(r, cc).fill = TF; w3.cell(r, cc).border = BD; w3.cell(r, cc).font = Font(name=F, bold=True)
txt(w3, r + 1, 3, 'うち調整が必要な差（夏油#17は例外のため除く）', True)
w3.cell(r + 1, 9, f'=SUMIF(B{H+1}:B{e3},"<>CX2509JKSIRG-GE17",I{H+1}:I{e3})').number_format = NUM
w3.cell(r + 1, 9).font = Font(name=F, bold=True)
r += 1
txt(w3, r + 2, 1, '※ここに載っていない品目は、Q列の払出とU列の差し引きをすると ロジとSAPが一致する（差0）。')
r += 1
txt(w3, r + 2, 1, '※神戸でU列の数を払い出さない品目（缶バッジ懐玉玉折421・渋谷事変932、ミニ色紙懐玉玉折284 など）は、神戸の販売数がU列より少ないと調整しきれない。その場合は残りを次の払出（返送後の検品差異など）に繰り越す。')
txt(w3, r + 3, 1, '※宿儺の指風お菓子・脱兎クリップのみはロジ対象外。Q列を払い出せば基準（お菓子12,000＝JLD在庫、クリップのみ40＝セット側の在庫）と一致する。')
w3.freeze_panes = f'D{H+1}'

# ------------------------------------------------------------------ 1-3.案件別の払出数量
w4 = wb.create_sheet('1-3.案件別の払出数量', 2)
txt(w4, 1, 1, '案件別の払出数量（案件①差異分／案件②神戸販売分）', True, 14)
txt(w4, 2, 1, '案件①差異分＝札幌・石川・仙台の検品差異のうち実物がない分（1.シートのM列−N列）を全部払い出す（SPJ様へ清算する数と同じ。入数のある品目はSAP単位）。')
txt(w4, 3, 1, '案件②神戸販売分＝1.シートのQ列から、案件①に移した差異（P列）を引いた数（梅田・仙台の払出漏れ、海外出荷データの訂正、ロジに合わせる追加払出）。神戸の販売数が決まったら、販売数から「払い出さない数」を引いた数も案件②で払い出す。')
txt(w4, 4, 1, '案件①で差異を全部払い出すため、SAPが既に少ない品目（1.シート⑤列）はその分だけ「神戸で払い出さない数」が増える。これでロジとSAPは一致する（右端の確認列が0）。')
hd4 = ['No.', 'JAN', '品目コード', '品目名', '入数', 'SAP 12/8\n合算',
       '【案件①差異分】\n12月の払出数\n(SAP単位)\n＝M−N', '案件①\n払出元', 'SPJ清算数\n(セット単位)', 'SPJ清算額\n(税込)',
       '【案件②神戸販売分】\n12月の払出数\n＝Q−P', '案件②の内訳', '案件②\n払出元',
       '【案件②】\n神戸の販売分から\n払い出さない数\n＝U＋⑤', '12月の払出\n合計\n(①＋②)', '12月払出後の\nSAP見込み', 'ロジ 12/8\n(SAP単位)', '確認：神戸後の差\n(ロジ−SAP−払い出さない数)\n0なら一致', '注意']
f4 = {7: PatternFill('solid', fgColor='7030A0'), 11: PatternFill('solid', fgColor='548235'), 14: PatternFill('solid', fgColor='C65911')}
head(w4, H + 1, hd4, [5, 15, 20, 34, 6, 11, 14, 12, 11, 11, 15, 30, 12, 15, 11, 12, 11, 15, 40], f4)
H4 = H + 1
cx_only = {}
r = H4 + 1; k = 1
for it in rows_all:
    c = it['code']; rr = rowmap[c]
    loc = byloc.get(c, {})
    for i, x in enumerate([k, ws.cell(rr, 2).value, c, it['name'], ws.cell(rr, 5).value], 1): w4.cell(r, i, x)
    w4.cell(r, 6, f'={S1}F{rr}')
    w4.cell(r, 7, f'=MAX(0,{S1}M{rr}-{S1}N{rr})')
    w4.cell(r, 9, f'={S1}X{rr}'); w4.cell(r, 10, f'={S1}AA{rr}')
    w4.cell(r, 11, f'={S1}Q{rr}-{S1}P{rr}')
    parts = []
    for col, lab in ((10, '梅田漏れ'), (11, '仙台漏れ'), (12, '海外訂正'), (20, 'ロジ調整')):
        val = ws.cell(rr, col).value
        if isinstance(val, (int, float)) and val: parts.append(f'{lab}{val:,}')
    w4.cell(r, 12, '／'.join(parts))
    w4.cell(r, 14, f'={S1}U{rr}+{S1}O{rr}')
    w4.cell(r, 15, f'=G{r}+K{r}')
    w4.cell(r, 16, f'=F{r}-O{r}')
    lg = ws.cell(rr, 22).value
    if isinstance(lg, (int, float)):
        w4.cell(r, 17, f'={S1}V{rr}'); w4.cell(r, 18, f'=Q{r}-P{r}-N{r}')
    else:
        w4.cell(r, 17, '（ロジ対象外）'); w4.cell(r, 18, '')
    # 払出元：12/8 SAPの在庫がある保管場所で足りるか
    cx = loc.get('CX01', 0); zz = loc.get('ZZ01', 0)
    q1 = max(0, (ws.cell(rr, 13).value or 0) - (ws.cell(rr, 14).value or 0))
    q2 = sum(v for v in [ws.cell(rr, cc).value for cc in (10, 11, 12, 20)] if isinstance(v, (int, float)))
    note = ''
    if c == 'CX2509JKSSKFINGER':
        s1 = s2 = 'その他(ZZ01)'
    else:
        s2 = 'CX催事(CX01)' if q2 else ''
        avail = cx - q2
        if q1 == 0: s1 = ''
        elif avail >= q1: s1 = 'CX催事(CX01)'
        else:
            s1 = f'CX催事{max(avail,0)}＋DBS倉庫{q1-max(avail,0)}'
            note = f'CX催事の在庫（{cx}）が足りないため、案件①の{q1-max(avail,0)}はDBS倉庫(DB00)から払い出す。'
    w4.cell(r, 8, s1); w4.cell(r, 13, s2)
    if c in keep_real: note = '差異はあるが実物あり（清算・払出とも対象外）。' + (note or '')
    if c == 'CX2509JKSIRG-GE17': note = '例外：遠藤さん持ち込み1個。神戸で2個とも売れたら販売分で2個払い出す（確認列−1は持ち込み分）。'
    if c == 'CX2509JKSDTPCHCLP2': note = '神戸ではセット側（ポーチ入りクリップセット）と同じ販売数を案件②で払い出す。'
    w4.cell(r, 19, note)
    for cc in range(1, 20):
        cell = w4.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if cc in (5, 6, 7, 9, 10, 11, 14, 15, 16, 17, 18): cell.number_format = NUM
        if cc in (12, 19): cell.alignment = wrap
    for cc, fl in ((7, PatternFill('solid', fgColor='E4DFEC')), (11, OK), (14, NG)):
        w4.cell(r, cc).fill = fl; w4.cell(r, cc).font = Font(name=F, bold=True)
    r += 1; k += 1
e4 = r - 1
txt(w4, r, 4, '合計', True)
for cc in (6, 7, 9, 10, 11, 14, 15, 16, 18):
    L = CL(cc); w4.cell(r, cc, f'=SUM({L}{H4+1}:{L}{e4})').number_format = NUM
for cc in range(1, 20): w4.cell(r, cc).fill = TF; w4.cell(r, cc).border = BD; w4.cell(r, cc).font = Font(name=F, bold=True)
txt(w4, r + 2, 1, '※案件①の数量（SAP単位）とSPJ清算数（セット単位）は同じもの。ポストカード5枚入15枚＝3セット、9枚入9枚＝1セット、宿儺の指風お菓子30個＝3セット。')
txt(w4, r + 3, 1, '※原価は払い出した数量に紐づくため、同じ数量を案件①と案件②の両方で払い出さないこと（二重払出になる）。')
w4.freeze_panes = f'E{H4+1}'

# ------------------------------------------------------------------ 2.検品差異の清算
w2 = wb.create_sheet('2.検品差異の清算（SPJ）', 2)
txt(w2, 1, 1, '札幌・石川・仙台開催分 検品差異の費用清算（SPJ様へ請求）', True, 14)
txt(w2, 2, 1, '元の清算額（数量差異確認ファイル）190,079円（税込）から、実物があるリング3品目を外す。SPJが報告した不良も清算対象（DBSに戻った時に不良として数えられていない可能性があるため）。マイナスの差異は清算しない。')
txt(w2, 3, 1, 'SAPの払出（1.シート）と、SPJへの請求（このシート）は別物。SAPが既に少ない品目は「払い出さない」が、請求はする。')
hd2 = ['No.', 'JAN', '品目名', '上代(税込)', '卸値(税込・67%)', '差異数', '元の清算額(税込)', '請求する数', '請求額(税込)', '請求額(税抜)', '内容・注意']
head(w2, H, hd2, [5, 15, 40, 11, 12, 8, 13, 10, 13, 13, 60])
r = H + 1; k = 1
excl = {'4515142545297': '実物あり（ロジに1個）→ 請求しない', '4515142545303': '実物あり（ロジに1個）→ 請求しない', '4515142545341': '実物あり（ロジ1個＋遠藤さん持ち込み1個）→ 請求しない'}
nt2 = {'4515142545143': '上代が「税込600／税抜273」で不一致。税込300円なら卸値201円（−201円）→ 売価を要確認',
       '4515142545228': '実際は完売で、販売数の記録が3セット少ない。差異として請求しても販売として精算しても同額',
       '4515142545136': 'SPJの不良報告5（札幌4・仙台1、不良交換 五条4個）を含む',
       '4515142545174': 'SPJの不良報告2（仙台）を含む', '4515142545389': 'SPJの不良報告1（仙台）を含む',
       '4515142545273': '札幌から金沢の間で1個行方不明（SPJ側）', '4515142545334': '仙台の売れ残り1個が返送されていない（SPJ側）'}
for jan, row in drow.items():
    if not row[8] or row[8] <= 0: continue
    q = 0 if jan in excl else row[8]
    vals = [k, jan, row[2], row[3], row[5], row[8], round(row[9] or 0), q]
    for i, x in enumerate(vals, 1): w2.cell(r, i, x)
    w2.cell(r, 9, f'=ROUND(E{r}*H{r},0)'); w2.cell(r, 10, f'=I{r}/1.1')
    w2.cell(r, 11, excl.get(jan, nt2.get(jan, '')))
    for cc in range(1, 12):
        cell = w2.cell(r, cc); cell.border = BD; cell.font = Font(name=F)
        if 4 <= cc <= 10: cell.number_format = NUM
        if cc == 11: cell.alignment = wrap
    if jan in excl:
        for cc in range(1, 12): w2.cell(r, cc).fill = NG
    if jan == '4515142545143': w2.cell(r, 11).fill = WAIT
    r += 1; k += 1
e2 = r - 1
txt(w2, r, 3, '合計', True)
for cc in (6, 7, 8, 9, 10):
    L = w2.cell(H, cc).column_letter; w2.cell(r, cc, f'=SUM({L}{H+1}:{L}{e2})').number_format = NUM
for cc in range(1, 12): w2.cell(r, cc).fill = TF; w2.cell(r, cc).border = BD; w2.cell(r, cc).font = Font(name=F, bold=True)
w2.freeze_panes = f'D{H+1}'

# ------------------------------------------------------------------ 0.はじめに・注意事項
w0 = wb.create_sheet('0.はじめに・注意事項', 0)
w0.column_dimensions['A'].width = 4; w0.column_dimensions['B'].width = 26; w0.column_dimensions['C'].width = 110
txt(w0, 1, 1, '呪術廻戦展（懐玉・玉折／渋谷事変） 12月の在庫払出 資料', True, 16)
txt(w0, 2, 1, '作成：2026/12/8　対象：SAP在庫（CX催事・DBS倉庫・その他）／ロジ（DBS倉庫のロジザード）　案件番号 619')
sections = [
 ('このファイルの見方', [
  ('1.12月払出まとめ', '品目ごとに、12月にSAPで払い出す数（確定＝Q列）・判断待ちの数・神戸会場の販売分で差し引く数（U列）をまとめた表。まずここを見る。'),
  ('1-3.案件別の払出数量', '案件①差異分（M−N）と案件②神戸販売分（Q−P）に分けた12月の払出数と払出元。原価を案件ごとに紐づけるためのシート。'),
  ('1-2.実施後も残る差異', 'Q列を払い出し、神戸の販売分からU列を払い出さなかった後も、ロジと合わない品目と差異数。'),
  ('2.検品差異の清算（SPJ）', '札幌・石川・仙台開催分の検品差異をSPJ様へ請求する金額。元の190,079円 → 116,379円（税込）。'),
  ('①②③（状況シート）', 'ロジ（12/8）とSAPを照合した状況。①東京差異の二重払出、②残る差異、③SAPを「減らさない」調整。前回作成のまま。'),
 ]),
 ('12月に払い出すもの（確定）', [
  ('①梅田の払出漏れ', '宿儺の指風お菓子 3,600個／ポストカード5枚入 4,528枚／9枚入 10,480枚。梅田でセット数・箱数のまま払い出し、入数（×10・×5・×9）を掛けていなかった分。'),
  ('②仙台の払出漏れ', '脱兎クリップのみ（JANなし）128。セット側（ポーチ入りクリップセット）だけ払い出していた分。'),
  ('②´海外出荷データの訂正', 'ブラインドミニ色紙 渋谷事変 100。11/17海外出荷の出荷データが100個誤って記載されていた分。担当営業に相談して訂正する。実際の差は9個。'),
  ('③札幌・石川・仙台の検品差異', '数量差異確認ファイルのI列のプラスの数（マイナスは無視）。入数のある品目は単位を換算（お菓子3セット＝30個、ポストカード3セット＝15枚・1セット＝9枚）。'),
  ('案件別に払い出す場合', '案件①差異分・案件②神戸販売分に分けて払い出すときは「1-3.案件別の払出数量」の数を使う。案件①＝検品差異を全部（SAP単位230＝SPJ清算183）、案件②＝Q列−差異分（18,867）、12月合計19,097。差異を全部払い出す分、神戸の販売分から払い出さない数は1,968に増える（1.シートのQ列・U列とは数が変わる）。'),
  ('払い出さない差異', '五条#15・五条#17・夏油#17 は実物がある（ロジ・遠藤さん持ち込み）ので払い出さない（③シートでは夏油#17を「1だけ払い出す」としていたが、遠藤さん持ち込み1個が分かったため0に変更）。缶バッジ渋谷事変69・ミニ色紙懐玉玉折94 などはSAPが既に少ないので払い出さない（1.シート⑤列）。'),
 ]),
 ('神戸会場（12/16〜1/7）の払出で守ること', [
  ('販売分から差し引く', '1.シートのオレンジ列の数だけ、神戸の販売分を払い出さない（缶バッジ懐玉玉折421・渋谷事変932、ミニ色紙懐玉玉折284 など）。神戸の販売数より多い場合は次の払出に繰り越す。'),
  ('セット商品', '脱兎ポーチ入りクリップセットと脱兎クリップのみは、必ず同じ数を同時に払い出す。'),
  ('宿儺の指風お菓子', '神戸向け500個（12/11出荷・JLDから納品）の販売分は通常どおり払い出す。12月の払出後のSAP 12,000個＝JLDの在庫。'),
 ]),
 ('必ず守るルール', [
  ('ロジとSAPは完全に一致させる', 'ロジが少ない分はSAPから払い出す。ロジが多い分はSAPから減らさない（SAPは数量を戻せないため、12月の差異払出を止める→神戸の販売分から払い出さない、の順で合わせる）。'),
  ('入数を掛ける', 'ポストカードセット5枚入×5、9枚入×9、宿儺の指風お菓子×10。販売数がセット数・箱数で来たら、SAPの単位に直してから払い出す。'),
  ('ロジに無い品目も処理する', 'お菓子（JLD保管）、脱兎クリップのみ（JANなし）も差異の処理をする。'),
  ('SPJの不良も清算対象', 'DBSに戻った時に不良として数えられていない可能性があるため、差異から除かない。'),
  ('残数0は問題なし', '払出後の残数が0になるのは問題ない。マイナスになるのはNG。'),
 ]),
 ('分かった原因', [
  ('東京差異の二重払出', '東京（池袋）の検品差異を、東京で減らしたうえに、名古屋の払出で「販売数(東京差異入り)」（清算AB列）を使ったため二重に減っている。缶バッジ懐玉玉折283・渋谷事変1,007、ミニ色紙懐玉玉折381 など計15品目。SAPの名古屋払出伝票の数量がAB列なら確定。'),
  ('検品差異の多くはSPJ側', 'SPJの会場間の転送数は前会場の理論在庫を写した数で、実際には数えていない。SPJの最終理論在庫とDBSに戻った数の差が検品差異。DBSの検品数はロジと一致している。'),
 ]),
 ('判断待ち（決まったら1.シート黄色列・③シートに反映）', [
  ('夏油 傑 イメージリング#11', 'ロジに合わせて3を払い出す（確定）。SAP22／ロジ19／清算28の原因（11/6までSAP「その他」に9個あった件）は別途確認。'),
  ('夏油 傑 イメージリング#17（例外）', 'ロジ1・SAP2。遠藤さん持ち込み1個があるため今は払い出さない。神戸の販売時に2個とも払い出す前提でよいか確認。'),
  ('ダイカットステッカー懐玉玉折の売価', '上代「税込600／税抜273」が不一致。税込300円なら清算 −201円。'),
  ('ポストカードセットの単位', 'SAPは枚、ロジはセット。ロジ×入数で比べて、5枚入は12枚払出、9枚入は20枚減らさない、で合わせている。'),
 ]),
]
r = 4
for title, rows in sections:
    txt(w0, r, 1, title, True, 12, 'FFFFFF', HF); w0.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3); r += 1
    for a, b in rows:
        txt(w0, r, 2, a, True); txt(w0, r, 3, b)
        for cc in (2, 3): w0.cell(r, cc).border = BD
        w0.row_dimensions[r].height = 32 if len(b) > 60 else 18
        r += 1
    r += 1
txt(w0, r, 1, '関連：memo/払出保留メモ.md（リポジトリ）に同じ内容を記録。', False, 9, '595959')

# 見出し・注記の行（A列だけに長い文章がある行）を表の幅で結合して読みやすくする
import math
from openpyxl.utils import get_column_letter as CL
for wsx in wb.worksheets:
    ncol = wsx.max_column
    total_w = sum((wsx.column_dimensions[CL(i)].width or 8.43) for i in range(1, ncol + 1))
    merged_rows = {m.min_row for m in wsx.merged_cells.ranges}
    for row in range(1, wsx.max_row + 1):
        a = wsx.cell(row, 1).value
        if not isinstance(a, str) or row in merged_rows:
            continue
        if any(wsx.cell(row, c).value not in (None, '') for c in range(2, ncol + 1)):
            continue
        size = wsx.cell(row, 1).font.sz or 10
        wsx.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
        wsx.cell(row, 1).alignment = Alignment(wrap_text=True, vertical='center', horizontal='left')
        lines = max(1, math.ceil(len(a) * 2.0 * (size / 10) / max(total_w, 1)))
        wsx.row_dimensions[row].height = max(18, lines * (size * 1.6))

# 表の中の長い文章（折り返しのセル）に合わせて行の高さを広げる
for wsx in wb.worksheets:
    merged_rows = {m.min_row for m in wsx.merged_cells.ranges if m.min_col == 1}
    for row in range(6, wsx.max_row + 1):
        if row in merged_rows:
            continue
        lines = 1
        for c in range(1, wsx.max_column + 1):
            cell = wsx.cell(row, c)
            if isinstance(cell.value, str) and not cell.value.startswith('=') and cell.alignment is not None and cell.alignment.wrap_text:
                w = wsx.column_dimensions[CL(c)].width or 8.43
                lines = max(lines, math.ceil(len(cell.value) * 2.0 / max(w, 1)))
        if lines > 1:
            wsx.row_dimensions[row].height = lines * 14 + 2

for wsx in wb.worksheets:
    wsx.page_setup.orientation = 'landscape'
    wsx.page_setup.paperSize = wsx.PAPERSIZE_A4
    wsx.page_setup.fitToWidth = 1
    wsx.page_setup.fitToHeight = 0
    wsx.sheet_properties.pageSetUpPr.fitToPage = True

order = ['0.はじめに・注意事項', '1.12月払出まとめ', '1-2.実施後も残る差異', '1-3.案件別の払出数量', '2.検品差異の清算（SPJ）']
wb._sheets.sort(key=lambda w: order.index(w.title) if w.title in order else 99)
wb.active = 0

wb.calculation = CalcProperties(fullCalcOnLoad=True)
out = '/home/user/Antigravity-test/output/呪術廻戦展_12月払出まとめ資料.xlsx'
wb.save(out)
print(out, wb.sheetnames)
