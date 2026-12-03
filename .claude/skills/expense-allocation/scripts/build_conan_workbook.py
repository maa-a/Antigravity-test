#!/usr/bin/env python3
"""名探偵コナンダイナー 経費按分ブック（数式版）を生成する。

使い方:
  python3 -I build_conan_workbook.py <仕入データ修正版.xlsx> <カフェPOS.csv> <POPUP POS.csv> <出力.xlsx>

構成（すべて Excel 数式で連動。Power Query の「すべて更新」は不要）:
  01_設定        開業日・休業日・RY料率・予約単価
  02_費目マスタ   大分類×中分類×詳細 → 計上方法・計算区分・既定の開催場所・連動指標
  03_仕入明細     原資（仕入データ）。大分類/中分類はプルダウン、計上方法・期間は自動（上書き列あり）
  04_販売実績     月×開催場所×指標の実績（POS・予約者数など）
  05_月別計上     仕入明細1行ごとの月別計上額（計算エンジン）
  06_全データ      費用項目ごと・開催場所ごとの月別計上額一覧（固定資産・リース含む全データ、自動集計）
  08_データ_固定資産無し  06 から固定資産・リースを除いた一覧（販管費含む、合計付き）
  09_会計事務所提出のみ  08 から販管費（賃料含む）も除いた原価の合計値のみ（【1】大分類別・【2】開催場所別）
ルールは references/rules.md の H章・I章に従う。ロジックを変えたらこのスクリプトと rules.md を同時に更新する。
"""
import sys, csv, datetime as dt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L

SRC, POS_CAFE, POS_POP, OUT = sys.argv[1:5]
FA_CSV = sys.argv[5] if len(sys.argv) > 5 else None   # 固定資産台帳CSV（社内経理作成。正として扱う）
OPEN = dt.date(2026, 11, 16)
MONTHS = []
y, m = 2026, 7
while (y, m) <= (2031, 10):
    MONTHS.append(dt.date(y, m, 1)); m += 1
    if m == 13: y, m = y + 1, 1
NROWS = 400          # 仕入明細の入力枠（追加発注用の空行を含む）
HDR = PatternFill('solid', fgColor='1F3864'); HFONT = Font(color='FFFFFF', bold=True)
SUB = PatternFill('solid', fgColor='D9E1F2'); INP = PatternFill('solid', fgColor='FFF2CC')
CALC = PatternFill('solid', fgColor='E2EFDA'); WARN = Font(color='C00000', bold=True)
thin = Side(style='thin', color='BFBFBF'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
NUM = '#,##0;[Red]-#,##0'; DATE = 'yyyy/mm/dd'; MON = 'yyyy"年"m"月"'

wb = openpyxl.Workbook()

def header(ws, row, titles, widths=None):
    for i, t in enumerate(titles, 1):
        c = ws.cell(row, i, t); c.fill = HDR; c.font = HFONT; c.alignment = Alignment(wrap_text=True, vertical='center'); c.border = BOX
    if widths:
        for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w

# ---------------- 01_設定 ----------------
ws = wb.active; ws.title = '01_設定'
ws['A1'] = '名探偵コナンダイナー 経費按分管理表（設定）'; ws['A1'].font = Font(bold=True, size=14)
rows = [
    ('案件名', '名探偵コナンダイナー', ''),
    ('開業日（3カ月按分の起算日）', OPEN, '2026/11/16 内覧会初日'),
    ('3カ月按分の月数', 3, '初月（開始日〜月末を日割り）＋翌月から3か月。開業分は 2026/11/16〜2027/2/28'),
    ('5年按分の月数', 60, '固定資産・リースのみ'),
    ('飲食RY 料率', 0.05, '税抜希望小売価格×5%×販売数量（契約 第11条）'),
    ('予約RY 料率', 0.05, '予約価格（税別）×5%×予約数'),
    ('特典RY 料率', 0.10, '最終納入価格（税別）×10%×製造数量（製造RY型）'),
    ('予約単価（税抜）※計算に使用', '=ROUND(B14/1.1,0)', '自動：税込の予約単価(B14)÷1.1。予約RYなどはすべて税抜で計算'),
    ('プレミアム特典 追加単価（税抜）※計算に使用', '=ROUND(B15/1.1,0)', '自動：税込の追加単価(B15)÷1.1'),
    ('物販販売手数料 率', 0.20, 'LTR→委員会。カフェ・POPUPとも（収入側・参考）'),
    ('予約単価（税込）入力', 770, '事前チケット購入費（税込）。変更はここに入力'),
    ('プレミアム特典 追加単価（税込）入力', 4730, 'プレミアム特典の追加料金（税込）。変更はここに入力'),
]
header(ws, 3, ['項目', '値', '備考'], [34, 18, 70])
for i, (k, v, n) in enumerate(rows, 4):
    ws.cell(i, 1, k); c = ws.cell(i, 2, v); c.fill = INP; ws.cell(i, 3, n)
    if isinstance(v, dt.date): c.number_format = DATE
    elif isinstance(v, float): c.number_format = '0%'
    elif isinstance(v, int) and v > 100: c.number_format = NUM
    elif isinstance(v, str) and v.startswith('='): c.number_format = NUM; c.fill = CALC
names = {'開業日': 'B5', '按分月数': 'B6', '償却月数': 'B7', '飲食RY率': 'B8', '予約RY率': 'B9',
         '特典RY率': 'B10', '予約単価': 'B11', 'プレミアム単価': 'B12'}
for n, ref in names.items():
    wb.defined_names[n] = DefinedName(n, attr_text=f"'01_設定'!${ref[0]}${ref[1:]}")
ws['A16'] = '休業日（3カ月按分の日数から除く）'; ws['A16'].font = Font(bold=True)
header(ws, 17, ['休業日', '理由', ''])
ws.cell(18, 1, dt.date(2026, 11, 18)).number_format = DATE; ws.cell(18, 2, '内覧会とプレオープンの間（営業なし）')
for r in range(18, 48): ws.cell(r, 1).fill = INP; ws.cell(r, 1).number_format = DATE
wb.defined_names['休業日'] = DefinedName('休業日', attr_text="'01_設定'!$A$18:$A$47")
ws['A49'] = '販売期間の終了日（期間按分の終わり）'; ws['A49'].font = Font(bold=True)
c = ws['B49']; c.value = dt.date(2031, 10, 31); c.number_format = DATE; c.fill = INP
ws['C49'] = '契約の運営期間の終わり（2031/10/31）。モノで割れない在庫計上（MG・製造RY・仮仕入RY）は 開始日〜この日 の販売日数で按分'
wb.defined_names['販売終了日'] = DefinedName('販売終了日', attr_text="'01_設定'!$B$49")
ws['E3'] = '使い方'; ws['E3'].font = Font(bold=True)
for i, t in enumerate([
    '① 03_仕入明細 に仕入（原資）を入力。大分類→中分類をプルダウンで選ぶと計上方法・按分期間が自動で入る',
    '② 計上方法や期間を変えたいときは「上書き」列に入力（例：追加発注を既存の期間に含める、期間変更）',
    '③ 04_販売実績 に毎月の POS（カフェ・POPUP別）と予約者数・プレミアム人数（検品後）を入力',
    '④ 05_月別計上・06_全データ・08/09_会計事務所提出 は数式で自動計算（入力不要）',
    '⑤ 休業日・開業日・料率は このシートで変更すると全体に反映',
    '黄色セル＝入力、緑セル＝自動計算',
], 4):
    ws.cell(i, 5, t)
ws.column_dimensions['E'].width = 100

# ---------------- 02_費目マスタ ----------------
wm = wb.create_sheet('02_費目マスタ')
methods = [  # 計上方法, 計算区分, 説明
    ('3カ月按分', '3カ月', '初月日割り＋翌月から3か月。各月の日数で残額を取り崩す'),
    ('販売数分を計上', '期間', '表記は販売数分を計上のまま。計算は販売期間按分（モノで割れないため 開始日〜販売終了日 の販売日数で按分。2026-12-03）'),
    ('在庫計上', '期間', '表記は在庫計上のまま。計算は販売期間按分（開始日〜販売終了日 の販売日数で単価を出し各月の販売日数分を計上。追加分は残りに加算。2026-12-03）'),
    ('製造RY型', '期間', '発注時に確定した金額を販売期間按分（2026-12-03）'),
    ('数量按分（参考）', '販売数', '総数量のうち当月に売れた（配った）数の分だけ計上（現在は未使用）'),
    ('期間按分（販売期間）', '期間', 'モノで割れない在庫計上（MG・製造RY・仮仕入RY など）。販売期間（開始日〜販売終了日、休業日除く）の日数で単価を出し、各月の販売日数分を計上。追加分は残りに加算（別行で同じ終了日まで按分）'),
    ('RY充当（前払RY）', 'RY充当', 'MG・版権使用料（版権元製造RY）: 合算して在庫のように扱い、毎月の販売RY（売上×料率）の分だけ順に取り崩す'),
    ('一括計上', '一括', '計上月に全額'),
    ('販管費（全額計上）', '一括', '販管費は按分しない。計上月に全額'),
    ('5年按分', '5年', '固定資産・リース（月数は設定シート）'),
    ('RY実績（仮仕入）', '一括', '版権元販売RYの仮仕入（11月にBS計上・四半期請求）。計上月に全額。前払RY（MG等）からは取り崩さない（2026-12-01 指示）'),
    ('販売RY（売上から自動計算）', '期間', '表記はそのまま。計算は販売期間按分（2026-12-03）'),
    ('発生時に設定', '未設定', '発生したらマスタの計上方法を決める'),
    ('紐づけ無し', '対象外', '委員会には紐づけない'),
    ('対象外', '対象外', '按分しない（釣銭準備金・重複削除など）'),
]
header(wm, 1, ['計上方法', '計算区分', '説明'], [26, 10, 70])
for i, r in enumerate(methods, 2):
    for j, v in enumerate(r, 1): wm.cell(i, j, v)
wb.defined_names['計上方法一覧'] = DefinedName('計上方法一覧', attr_text=f"'02_費目マスタ'!$A$2:$A${1+len(methods)}")
wb.defined_names['計算区分一覧'] = DefinedName('計算区分一覧', attr_text=f"'02_費目マスタ'!$B$2:$B${1+len(methods)}")

SGA = ['本部人件費', '福利厚生費', '教育研修費', '旅費交通費', '通信費', '運賃', '広告宣伝費', '接待交際費', '会議費', '販売促進費',
       '水道光熱費', '消耗品費', '租税公課', '新聞図書費', '店舗人件費', '業務委託費', '保管料', '採用費', 'システム関連費', '衛生管理費',
       'クレジット手数料', '支払手数料', '支払手数料（経営指導料）', 'リース料', '賃借料', '保険料', '修繕費', '寄付金', '雑費', '減価償却費', 'その他収入支出']
# (大分類, 中分類, 詳細, 計上方法, 既定の開催場所, 既定の連動指標, 備考)
master = [
    ('飲食', '食材原価', '', '販売数分を計上', 'カフェ', '飲食販売数', 'コースターは食材原価に含める決定あり（要確認）'),
    ('飲食', '版権元RY', '', '販売RY（売上から自動計算）', 'カフェ', '', '税抜希望小売価格×5%×販売数量'),
    ('飲食', '版権元販売RY', '', '在庫計上', 'カフェ', '', '飲食物ライセンス料の仮仕入（毎月）。在庫計上として運営期間で販売期間按分'),
    ('飲食', 'BBV飲食フィー', '', '販売数分を計上', 'カフェ', '飲食販売数', ''),
    ('飲食', '飲食資材', '', '3カ月按分', 'カフェ', '', '飲食特典も含む（費目名には書かない）。テイクアウトボトルもここ'),
    ('飲食', '飲食資材付随原価', '', '3カ月按分', 'カフェ', '', ''),
    ('飲食', '物流費', '', '一括計上', 'カフェ', '', '飲食関連の材料の発送費'),
    ('予約', '予約特典原価', '', '在庫計上', 'カフェ', '予約者数', 'プレミアム特典は検品後に人数確定。POPUPは予約なし'),
    ('予約', '版権元RY', '', '販売RY（売上から自動計算）', 'カフェ', '', '予約価格×5%×予約数'),
    ('予約', '版権元販売RY', '', '在庫計上', 'カフェ', '', '予約ライセンス料の仮仕入（毎月）。在庫計上として運営期間で販売期間按分'),
    ('予約', '版権元RY', '特典RY', '製造RY型', 'カフェ', '予約者数', '最終納入価格×10%×製造数量'),
    ('予約', 'レッグス＋HVCフィー', '', '発生時に設定', 'カフェ', '', 'レッグスフィー20%はMD在庫のみで対象外。HVCは確認中'),
    ('予約', 'BBV予約フィー', '', '発生時に設定', 'カフェ', '', ''),
    ('予約', 'サーバー費', '', '一括計上', 'カフェ', '', 'WEB費'),
    ('共通', 'MG', '', '在庫計上', 'カフェ', '', 'MGは在庫計上。追加MGも同じ在庫に加算し、運営期間で販売期間按分'),
    ('共通', 'MG相殺分', '', '発生時に設定', '両方', '', ''),
    ('共通', 'BBV固定費', '', '発生時に設定', '両方', '', ''),
    ('共通', '版権元製造RY', '', '在庫計上', 'カフェ', '', '版権元製造RYは在庫計上（MGとは別）。追加分も加算し、運営期間で販売期間按分'),
    ('共通', '版権使用料', '', '在庫計上', 'カフェ', '', '版権元製造RYとして在庫計上（MGとは別）。運営期間で販売期間按分'),
    ('共通', 'ノベルティ原価', '', '3カ月按分', '両方', '', '季節・1周年記念など'),
    ('共通', 'デザイン費', '', '3カ月按分', '両方', '', '品目コード按分しない'),
    ('共通', 'AWS使用料', '', '発生時に設定', '両方', '', ''),
    ('共通', '施工装飾費', '', '3カ月按分', '両方', '', '品目コード按分しない'),
    ('共通', 'その他雑費', '', '一括計上', '両方', '', 'チラシ・ポスター・POP・備品代'),
    ('その他', '消耗資材原価', '', '3カ月按分', 'カフェ', '', '店舗資材（マグ・トレー・プレート・アクスタ等）'),
    ('その他', '消耗資材原価', '巾着袋・ポリ袋・保冷剤', '在庫計上', 'カフェ', '飲食販売数', '食材原価同様'),
    ('その他', '消耗資材原価', 'ショッパー', '紐づけ無し', 'カフェ', '', '現時点では委員会紐づけ無し'),
    ('その他', '釣銭準備金', '', '対象外', 'カフェ', '', 'アサヒセキュリティへ一括支払で管理'),
    ('固定資産', '減価償却', '', '対象外', 'カフェ', '', '固定資産台帳（07_固定資産）で計上。仕入明細で固定資産の取得代金を入れた場合は対象外'),
] + [('販管費', s, '', '対象外' if s == 'リース料' else '販管費（全額計上）', '両方', '', 'リース資産は固定資産台帳（07）の減価償却で計上。リース料の請求は二重計上しないよう対象外' if s == 'リース料' else '') for s in SGA]
wm['E1'] = '費目マスタ（キー = 大分類|中分類|詳細。詳細が空の行が標準）'; wm['E1'].font = Font(bold=True)
header_cols = ['キー', '大分類', '中分類', '詳細', '計上方法', '既定の開催場所', '既定の連動指標', '備考']
for j, t in enumerate(header_cols, 5):
    c = wm.cell(2, j, t); c.fill = HDR; c.font = HFONT
for w, col in zip([30, 10, 20, 22, 26, 12, 14, 60], 'EFGHIJKL'): wm.column_dimensions[col].width = w
for i, r in enumerate(master, 3):
    wm.cell(i, 5, f'=F{i}&"|"&G{i}&"|"&H{i}').fill = CALC
    for j, v in enumerate(r, 6):
        c = wm.cell(i, j, v)
        if j in (6, 7, 8, 9, 10, 11): c.fill = INP
MEND = 2 + len(master) + 40   # 追加用の空き行
for i in range(3 + len(master), MEND + 1):
    wm.cell(i, 5, f'=IF(F{i}="","",F{i}&"|"&G{i}&"|"&H{i})').fill = CALC
    for j in range(6, 12): wm.cell(i, j).fill = INP
for n, col in [('M_キー', 'E'), ('M_計上方法', 'I'), ('M_場所', 'J'), ('M_指標', 'K')]:
    wb.defined_names[n] = DefinedName(n, attr_text=f"'02_費目マスタ'!${col}$3:${col}${MEND}")
dv = DataValidation(type='list', formula1='計上方法一覧', allow_blank=True); wm.add_data_validation(dv); dv.add(f'I3:I{MEND}')
# 大分類→中分類 のリスト（プルダウン用）
big = []
for r in master:
    if r[0] not in big: big.append(r[0])
wm['N1'] = '大分類'; wm['N1'].font = Font(bold=True)
for i, b in enumerate(big, 2): wm.cell(i, 14, b)
wb.defined_names['大分類一覧'] = DefinedName('大分類一覧', attr_text=f"'02_費目マスタ'!$N$2:$N${1+len(big)}")
for j, b in enumerate(big, 16):
    wm.cell(1, j, b).font = Font(bold=True)
    mids = []
    for r in master:
        if r[0] == b and r[1] not in mids: mids.append(r[1])
    for i, mm in enumerate(mids, 2): wm.cell(i, j, mm)
    wb.defined_names[f'中_{b}'] = DefinedName(f'中_{b}', attr_text=f"'02_費目マスタ'!${L(j)}$2:${L(j)}${1+len(mids)}")
    wm.column_dimensions[L(j)].width = 18
wm['P40'] = '※プルダウンの中分類リスト。マスタに中分類を追加したらここにも追加'

# ---------------- 03_仕入明細 ----------------
wp = wb.create_sheet('03_仕入明細')
cols = ['No', '計上月', '取引先', '内容', '税抜額', 'フラグ', '大分類', '中分類', '詳細', '計上方法（自動）', '計上方法（上書き）',
        '適用 計上方法', '計算区分', '開催場所（自動）', '開催場所（上書き）', '適用 開催場所', '開始日（上書き）', '終了日（上書き）',
        '適用 開始日', '適用 終了日', '連動指標', '総数量（製造・納品数）', '計上累計', '未計上残高', 'チェック', '元データ 費目', '修正メモ']
widths = [5, 10, 26, 44, 13, 10, 9, 18, 14, 22, 18, 22, 8, 10, 10, 10, 11, 11, 11, 11, 12, 12, 13, 13, 26, 16, 40]
wp['A1'] = '仕入明細（原資）　黄色=入力 / 緑=自動　※追加発注は空き行に入力。期間変更は上書き列'; wp['A1'].font = Font(bold=True)
header(wp, 2, cols, widths)
wp.freeze_panes = 'E3'
src = openpyxl.load_workbook(SRC, read_only=True, data_only=True)['Sheet1']
BIG = {'食材原価': '飲食', '飲食資材': '飲食', '飲食資材付随原価': '飲食', 'BBV飲食フィー': '飲食', '物流費': '飲食',
       '予約特典原価': '予約', 'レッグス＋HVCフィー': '予約', 'BBV予約フィー': '予約', 'サーバー費': '予約',
       'MG': '共通', '版権元製造RY': '共通', 'MG相殺分': '共通', 'BBV固定費': '共通', '版権使用料': '共通', 'ノベルティ原価': '共通', 'デザイン費': '共通',
       'AWS使用料': '共通', '施工装飾費': '共通', 'その他雑費': '共通', '消耗資材原価': 'その他'}
import re as _re0
_re_note = _re0.compile(r'開催場所 (カフェ|POPUP|両方)')
data = []
for r in src.iter_rows(min_row=4, values_only=True):
    if not (r[5] or r[6]) or not isinstance(r[1], (int, float)): continue
    no, mon, vendor, content, amt, flag, himoku = int(r[1]), r[3], r[5], r[6], r[18], r[15], r[21]
    memo = r[27] if len(r) > 27 else None
    wnote = str(r[22] or '')
    # 備考(W)の【按分】行を正とする（ユーザーが仕入データ側で計上方法・開催場所を指定・変更できる。2026-11-30）
    ov_m = ov_p = None
    line = next((x for x in wnote.splitlines() if x.startswith('【按分】')), '')
    if line:
        for key, mth in (('前払RY', 'RY充当（前払RY）'), ('対象外', '対象外'), ('3カ月按分', '3カ月按分'), ('在庫計上', '在庫計上'),
                         ('販売数分', '販売数分を計上'), ('一括計上', '一括計上'), ('按分しない', '販管費（全額計上）')):
            if key in line: ov_m = mth; break
        mp = _re_note.search(line)
        if mp: ov_p = mp.group(1)
    memo = ' / '.join(x for x in (wnote.strip(), str(memo or '').strip()) if x) or None
    mon = dt.date(1899, 12, 30) + dt.timedelta(days=int(mon)) if isinstance(mon, (int, float)) else mon
    if flag == '削除(重複)': big_, mid = '', ''
    elif flag == '販管費' and himoku in ('デザイン費', 'ノベルティ原価', '版権使用料', 'MG', '版権元製造RY', '消耗資材原価'):
        big_, mid = BIG.get(himoku, '共通'), himoku   # 原価の費目は販管費フラグでも原価として扱う（2026-12-03 ユーザー指示）
    elif flag == '販管費': big_, mid = '販管費', ('雑費' if himoku == 'その他雑費' else himoku)   # 販管費のその他雑費は雑費に集約（2026-12-03）
    elif himoku == 'その他': big_, mid = 'その他', '釣銭準備金'
    else: big_, mid = BIG.get(himoku, ''), himoku
    if himoku == '版権元販売RY': big_ = '予約' if '予約' in str(content) else '飲食'   # 仮仕入（2026-12-01）
    if himoku in ('MG', '版権使用料', '版権元製造RY', '版権元販売RY'):   # ロイヤリティはそれぞれ在庫計上し、販売期間で按分（2026-12-03）
        ov_m = '在庫計上'; ov_p = ov_p or 'カフェ'   # 前払RYはカフェの販売に連動   # フラグが販管費(開業費)でも前払RYとして扱う（H-21/H-22）※要確認
    if str(vendor).startswith('株式会社東急レクリエーション'): ov_p = ov_p or 'カフェ'
    ov_s = dt.date(2026, 12, 1) if ('相殺' in str(content) and '前払費用' in str(content)) else None   # 前払費用は翌月(12月)に計上
    # ※仕入データの No は振り直されることがあるため、行の特定は No ではなく内容で行う（2026-12-03）
    c_ = str(content)
    fa_note = None
    if 'デジタルスタンプカード' in c_ or 'FRP制作' in c_:   # 固定資産台帳(12/2版) 017 デジタル会員証・018 FRP制作費 で償却 → 対象外
        ov_m = '対象外'; fa_note = '固定資産台帳（12/2版）で償却するため按分対象外'
    if flag == 'その他' and ('固定資産' in wnote or 'レーン関連費用' in c_):   # 固定資産の取得代金（台帳の減価償却で計上）
        big_, mid = '固定資産', '減価償却'; ov_m = '対象外'; fa_note = '固定資産の取得代金。費用は固定資産台帳の減価償却で計上するため按分対象外'
    # 食材原価（販売数分を計上）も在庫計上と同じく販売期間按分（2026-12-03 変更。以前は計上月に全額）
    if 'ﾃｲｸｱｳﾄﾎﾞﾄﾙ特殊試験' in c_: big_, mid = '飲食', '飲食資材付随原価'   # テイクアウトボトル特殊試験費（2026-11-29 指示）
    if fa_note: memo = ' / '.join(x for x in (memo, fa_note) if x)
    if big_ == '販管費' and ov_m not in ('対象外',):   # 販管費は按分せず計上月に全額（消耗品費の3カ月按分指定も一括に。2026-12-03）
        ov_m = '販管費（全額計上）'
    if flag == '販管費' and big_ not in ('販管費', '固定資産', ''):
        memo = ' / '.join(x for x in (memo, '仕入データのフラグは販管費だが費目が原価のため原価（' + big_ + '）として按分') if x)
        if ov_m == '販管費（全額計上）': ov_m = None
    data.append((no, mon.replace(day=1), vendor, str(content).replace('\n', ' '), amt, flag, big_, mid, himoku, memo, ov_m, ov_p, ov_s))
FIRST = 3
# No → (連動指標, 総数量, 出所メモ)  出所: 【コナンダイナー】MD計画 ver.5.0「【資材】発注一覧」合計（予備含む製造数）
PREM = ('プレミアム人数', 5000, 'MD計画【資材】発注一覧: プレミアム予約特典 製造数5,000（7種計・予備含む）')
NORM = ('予約者数', 40005, 'MD計画【資材】発注一覧: 通常予約特典 カード付き招待状 製造数40,005（予備含む）')
NAZO = ('謎解き配布数', 15000, 'MD計画【資材】発注一覧: 謎解きクリア特典202612 ステッカー 製造数15,000')
ALLT = ('予約者数', 45005, '予約特典全般の生産管理費 → 通常40,005＋プレミアム5,000 の製造数合計で按分（2026-11-29 指示）')
def qty_for(d):   # 予約特典原価の行を内容で判定（No は使わない）
    if d[7] != '予約特典原価': return None
    c_ = d[3]
    if '謎解' in c_: return NAZO
    if '通常予約特典' in c_: return NORM
    if '生産管理費' in c_: return ALLT
    return PREM
DEF_IND = {(r[0], r[1]): r[5] for r in master if r[2] == ''}
for k in range(NROWS):
    r = FIRST + k
    if k < len(data):
        no, mon, vendor, content, amt, flag, big_, mid, himoku, memo, ov_m, ov_p, ov_s = data[k]
        vals = {1: no, 2: mon, 3: vendor, 4: content, 5: amt, 6: flag, 7: big_ or None, 8: mid or None, 26: himoku, 27: memo}
        for c, v in vals.items(): wp.cell(r, c, v)
        if flag == '削除(重複)': wp.cell(r, 11, '対象外')
        if ov_m: wp.cell(r, 11, ov_m)
        if ov_s: wp.cell(r, 17, ov_s)
        if ov_p: wp.cell(r, 15, ov_p)
    for c in (1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 15, 17, 18, 21, 22): wp.cell(r, c).fill = INP
    wp.cell(r, 2).number_format = MON; wp.cell(r, 5).number_format = NUM
    key = f'G{r}&"|"&H{r}&"|"&I{r}'; key0 = f'G{r}&"|"&H{r}&"|"'
    f = {
        10: f'=IF(H{r}="","",IFERROR(INDEX(M_計上方法,MATCH({key},M_キー,0)),IFERROR(INDEX(M_計上方法,MATCH({key0},M_キー,0)),IF(G{r}="販管費","販管費（全額計上）","マスタ未登録"))))',
        12: f'=IF(K{r}<>"",K{r},J{r})',
        13: f'=IF(OR(E{r}="",L{r}=""),"",IFERROR(INDEX(計算区分一覧,MATCH(L{r},計上方法一覧,0)),"未設定"))',
        14: f'=IF(H{r}="","",IFERROR(INDEX(M_場所,MATCH({key},M_キー,0)),IFERROR(INDEX(M_場所,MATCH({key0},M_キー,0)),IF(G{r}="販管費","両方",""))))',
        16: f'=IF(O{r}<>"",O{r},N{r})',
        19: f'=IF(B{r}="","",IF(Q{r}<>"",Q{r},MAX(開業日,B{r})))',
        20: f'=IF(S{r}="","",IF(R{r}<>"",R{r},IF(M{r}="5年",EOMONTH(S{r},償却月数-1),IF(M{r}="3カ月",EOMONTH(S{r},按分月数),IF(M{r}="期間",販売終了日,"")))))',
        23: f"=IF(E{r}=\"\",\"\",SUM('05_月別計上'!H{r}:{L(7+len(MONTHS))}{r}))",
        24: f'=IF(E{r}="","",E{r}-W{r})',
        25: (f'=IF(E{r}="","",IF(J{r}="マスタ未登録","大分類・中分類を確認",IF(M{r}="未設定","計上方法が未設定",'
             f'IF(AND(M{r}="販売数",OR(U{r}="",N(V{r})=0)),"連動指標・総数量を入力",IF(AND(M{r}<>"対象外",X{r}<>0,T{r}<>"",T{r}<MAX(\'04_販売実績\'!A:A)),"期間終了後も残高あり","")))))'),
    }
    for c, v in f.items():
        cell = wp.cell(r, c, v); cell.fill = CALC
    if k < len(data) and data[k][6]:   # 連動指標の初期値＝マスタの既定（入力セルなので後から変更可）
        ind = DEF_IND.get((data[k][6], data[k][7]), '')
        if ind: wp.cell(r, 21, ind)
        if qty_for(data[k]):
            ind, qty, note = qty_for(data[k])
            wp.cell(r, 21, ind); wp.cell(r, 22, qty)
            old = data[k][9] or ''
            wp.cell(r, 27, (old + ' / ' if old else '') + '総数量: ' + note)
    for c in (19, 20, 17, 18): wp.cell(r, c).number_format = DATE
    for c in (23, 24, 22): wp.cell(r, c).number_format = NUM
    wp.cell(r, 25).font = WARN
LAST = FIRST + NROWS - 1
dv1 = DataValidation(type='list', formula1='大分類一覧', allow_blank=True); wp.add_data_validation(dv1); dv1.add(f'G{FIRST}:G{LAST}')
dv2 = DataValidation(type='list', formula1='INDIRECT("中_"&G3)', allow_blank=True); wp.add_data_validation(dv2); dv2.add(f'H{FIRST}:H{LAST}')
dv3 = DataValidation(type='list', formula1='計上方法一覧', allow_blank=True); wp.add_data_validation(dv3); dv3.add(f'K{FIRST}:K{LAST}')
dv4 = DataValidation(type='list', formula1='"カフェ,POPUP,両方"', allow_blank=True); wp.add_data_validation(dv4); dv4.add(f'O{FIRST}:O{LAST}')
dv5 = DataValidation(type='list', formula1='"原価,販管費,その他,削除(重複)"', allow_blank=True); wp.add_data_validation(dv5); dv5.add(f'F{FIRST}:F{LAST}')
dv6 = DataValidation(type='list', formula1="'04_販売実績'!$H$3:$H$12", allow_blank=True); wp.add_data_validation(dv6); dv6.add(f'U{FIRST}:U{LAST}')

# ---------------- 04_販売実績 ----------------
wsr = wb.create_sheet('04_販売実績')
wsr['A1'] = '販売実績（月×開催場所×指標）　POS は店舗別CSV（カフェ用・POPUP用）を正とする'; wsr['A1'].font = Font(bold=True)
header(wsr, 2, ['月', '開催場所', '指標', '値', '期間・出所', '', '', '指標一覧', '説明'], [11, 10, 18, 14, 50, 2, 2, 18, 50])
inds = [('飲食売上(税抜)', '飲食RYの基準（税抜希望小売価格×数量）'), ('飲食販売数', '飲食の販売点数'), ('予約者数', '事前チケット購入者数（税込770円）'),
        ('プレミアム人数', 'プレミアム特典付き（+税込4,730円）。検品後に確定'), ('物販売上(税抜)', ''), ('物販販売数', ''), ('ショッパー販売数', ''), ('来場者数', ''), ('謎解き配布数', '謎解きクリア特典ステッカーの配布数')]
for i, (n, d) in enumerate(inds, 3): wsr.cell(i, 8, n); wsr.cell(i, 9, d)
def pos_sum(path):
    g = {'飲食売上(税抜)': 0, '飲食販売数': 0, '物販売上(税抜)': 0, '物販販売数': 0, 'ショッパー販売数': 0}
    for r in csv.DictReader(open(path, encoding='cp932')):
        code = r['商品コード']
        if code == '合計': continue
        if code.startswith('3402'):
            g['飲食売上(税抜)'] += int(r['純売上(税抜)']); g['飲食販売数'] += int(r['販売点数'])
        elif r['部門名'] == '包材':
            g['ショッパー販売数'] += int(r['販売点数'])
        elif code.startswith('45'):
            g['物販売上(税抜)'] += int(r['純売上(税抜)']); g['物販販売数'] += int(r['販売点数'])
    return g
nov = dt.date(2026, 11, 1); rr = 3
for place, path in (('カフェ', POS_CAFE), ('POPUP', POS_POP)):
    for k, v in pos_sum(path).items():
        if place == 'POPUP' and k.startswith('飲食'): continue
        for c, val in enumerate([nov, place, k, v, 'POS 2026/11/16〜11/28（暫定・月末分未反映）'], 1): wsr.cell(rr, c, val)
        rr += 1
for c, val in enumerate([nov, 'カフェ', '予約者数', 2588, '売上進捗表 日別売上 11/19〜11/30 予約者数（予約済み）'], 1): wsr.cell(rr, c, val)
rr += 1
for c, val in enumerate([nov, 'カフェ', 'プレミアム人数', 698, 'プレミアム特典 出数 11/19〜11/30（予約サイト集計「121算出データ」、12/1受領）'], 1): wsr.cell(rr, c, val)
rr += 1
for r in range(3, 403):
    wsr.cell(r, 1).number_format = MON; wsr.cell(r, 4).number_format = NUM
    for c in (1, 2, 3, 4, 5): wsr.cell(r, c).fill = INP
dvp = DataValidation(type='list', formula1='"カフェ,POPUP"', allow_blank=True); wsr.add_data_validation(dvp); dvp.add('B3:B402')
dvi = DataValidation(type='list', formula1='$H$3:$H$11', allow_blank=True); wsr.add_data_validation(dvi); dvi.add('C3:C402')
wsr.freeze_panes = 'A3'

# ---------------- 05_月別計上 ----------------
we = wb.create_sheet('05_月別計上')
we['A1'] = '月別計上（計算エンジン）　仕入明細の各行を計上方法ごとに月別へ展開。入力不要'; we['A1'].font = Font(bold=True)
fixed = ['No', '大分類', '中分類', '内容', '開催場所', '計算区分', '税抜額']
for i, t in enumerate(fixed, 1):
    c = we.cell(2, i, t); c.fill = HDR; c.font = HFONT
for j, mth in enumerate(MONTHS):
    c = we.cell(2, 8 + j, mth); c.fill = HDR; c.font = HFONT; c.number_format = MON
for w, col in zip([5, 8, 18, 40, 8, 8, 13], 'ABCDEFG'): we.column_dimensions[col].width = w
for j in range(len(MONTHS)): we.column_dimensions[L(8 + j)].width = 12
we.freeze_panes = 'H3'
P = "'03_仕入明細'!"
SR = "'04_販売実績'!"
RAT = FIRST + NROWS + 1
RYF, RYR, RYT = RAT + 2, RAT + 3, RAT + 4
for k in range(NROWS):
    r = FIRST + k
    for c, ref in zip(range(1, 8), ['A', 'G', 'H', 'D', 'P', 'M', 'E']):
        we.cell(r, c, f'=IF({P}$E{r}="","",{P}{ref}{r})')
    we.cell(r, 7).number_format = NUM
    T = f'{P}$E{r}'; S = f'{P}$S{r}'; E = f'{P}$T{r}'; CODE = f'{P}$M{r}'
    for j in range(len(MONTHS)):
        col = L(8 + j); MS = f'{col}$2'; ME = f'EOMONTH({col}$2,0)'
        prior = '0' if j == 0 else f'SUM($H{r}:{L(7 + j)}{r})'
        lo = f'MAX({S},{MS})'; hi = f'MIN({E},{ME})'
        d = f'IF({hi}<{lo},0,{hi}-{lo}+1-COUNTIFS(休業日,">="&{lo},休業日,"<="&{hi}))'
        rd = f'IF({E}<{lo},0,{E}-{lo}+1-COUNTIFS(休業日,">="&{lo},休業日,"<="&{E}))'
        rem = f'({T}-{prior})'
        three = f'IF({d}<=0,0,IF({rd}<={d},{rem},MIN(ROUNDUP({rem}/{rd},0)*{d},{rem})))'
        q = f'SUMIFS({SR}$D:$D,{SR}$A:$A,{MS},{SR}$C:$C,{P}$U{r})'
        cq = f'SUMIFS({SR}$D:$D,{SR}$A:$A,"<="&{MS},{SR}$C:$C,{P}$U{r})'
        cqb = f'SUMIFS({SR}$D:$D,{SR}$A:$A,"<"&{MS},{SR}$C:$C,{P}$U{r})'   # 前月までの累計数量
        started = f'{MS}>=DATE(YEAR({S}),MONTH({S}),1)'
        # 残額 × 当月数量 ÷ 残数量（総数量−前月までの累計）。追加発注は既存の按分に加算され、残りの数量で按分される（2026-12-01）
        sales = f'IF(OR(N({P}$V{r})<=0,NOT({started})),0,IF({cq}>={P}$V{r},{rem},MIN(ROUND({rem}*{q}/({P}$V{r}-{cqb}),0),{rem})))'
        OM = f'IF({P}$Q{r}<>"",{P}$Q{r},{P}$B{r})'
        once = f'IF(AND(YEAR({OM})=YEAR({MS}),MONTH({OM})=MONTH({MS})),{T},0)'
        idx = f'((YEAR({MS})-YEAR({S}))*12+MONTH({MS})-MONTH({S})+1)'
        n = f'((YEAR({E})-YEAR({S}))*12+MONTH({E})-MONTH({S})+1)'
        five = f'IF(OR({idx}<1,{idx}>{n}),0,IF({idx}={n},{rem},ROUND({T}/{n},0)))'
        used = '0' if r == FIRST else f'SUMIFS({col}$3:{col}{r-1},$F$3:$F{r-1},"RY充当")'   # MG・版権使用料を1つの枠（版権元製造RY）で順に取り崩す
        ryuse = f'IF({MS}<DATE(YEAR({S}),MONTH({S}),1),0,MIN({rem},MAX(0,{col}${RYT}-{used})))'
        fm = (f'=IF({T}="",0,IF({CODE}="一括",{once},IF(OR({CODE}="3カ月",{CODE}="期間"),{three},IF({CODE}="販売数",{sales},'
              f'IF({CODE}="5年",{five},IF({CODE}="RY充当",{ryuse},0))))))')
        c = we.cell(r, 8 + j, fm); c.number_format = NUM
# 開催場所の比率（両方 の配分）
we.cell(RAT, 4, 'カフェ比率（「両方」をカフェ/POPUPに分ける率 = 物販売上の比。POPUPの実績が無い月は100%カフェ）※仮').font = Font(bold=True)
for j in range(len(MONTHS)):
    col = L(8 + j)
    cafe = f'SUMIFS({SR}$D:$D,{SR}$A:$A,{col}$2,{SR}$B:$B,"カフェ",{SR}$C:$C,"物販売上(税抜)")'
    pop = f'SUMIFS({SR}$D:$D,{SR}$A:$A,{col}$2,{SR}$B:$B,"POPUP",{SR}$C:$C,"物販売上(税抜)")'
    c = we.cell(RAT, 8 + j, f'=IF({pop}=0,1,{cafe}/({cafe}+{pop}))'); c.number_format = '0.0%'; c.fill = CALC
for rr_, label in ((RYF, '飲食RY（カフェ飲食売上(税抜)×飲食RY率）'), (RYR, '予約RY（(予約者数×予約単価＋プレミアム人数×プレミアム単価)×予約RY率）'), (RYT, '販売RY合計（MG・版権使用料の取り崩し基準。仮仕入は含めない）')):
    we.cell(rr_, 4, label).font = Font(bold=True)
for j in range(len(MONTHS)):
    col = L(8 + j)
    kf = f'SUMIFS({P}$E:$E,{P}$M:$M,"RY実績",{P}$G:$G,"飲食",{P}$B:$B,{col}$2)'
    kr = f'SUMIFS({P}$E:$E,{P}$M:$M,"RY実績",{P}$G:$G,"予約",{P}$B:$B,{col}$2)'
    pf = f'ROUND(SUMIFS({SR}$D:$D,{SR}$A:$A,{col}$2,{SR}$B:$B,"カフェ",{SR}$C:$C,"飲食売上(税抜)")*飲食RY率,0)'
    pr = f'ROUND((SUMIFS({SR}$D:$D,{SR}$A:$A,{col}$2,{SR}$C:$C,"予約者数")*予約単価+SUMIFS({SR}$D:$D,{SR}$A:$A,{col}$2,{SR}$C:$C,"プレミアム人数")*プレミアム単価)*予約RY率,0)'
    we.cell(RYF, 8 + j, f'={pf}')
    we.cell(RYR, 8 + j, f'={pr}')
    we.cell(RYT + 1, 8 + j, f'=SUMIFS({P}$E:$E,{P}$H:$H,"版権元販売RY",{P}$B:$B,{col}$2)')
    we.cell(RYT, 8 + j, f'={col}{RYF}+{col}{RYR}')
    for rr_ in (RYF, RYR, RYT, RYT + 1): we.cell(rr_, 8 + j).number_format = NUM; we.cell(rr_, 8 + j).fill = CALC
we.cell(RYT + 1, 4, '参考：仮仕入（版権元販売RY）合計。前払RYからは取り崩さず、計上月に全額計上').font = Font(bold=True)
wb.defined_names['カフェ比率'] = DefinedName('カフェ比率', attr_text=f"'05_月別計上'!$H${RAT}:${L(7 + len(MONTHS))}${RAT}")

# ---------------- 07_固定資産 ----------------
wf = wb.create_sheet('07_固定資産')
wf['A1'] = '固定資産台帳（委員会・社内経理作成。正として扱う）の月別償却額（会計）。開催場所はカフェ。出所: 台帳CSV「202611」（リース期間5ヶ月→60ヶ月に修正）。台帳PDF（2026/11/20出力、2026/11/30受領分も同一）と会計の償却額は一致（2026年11〜12月 4,114,544円）'; wf['A1'].font = Font(bold=True)
fa_cols = ['資産コード', '資産名', '科目', '数量', '供用開始日', '会計 償却方法', '会計 耐用(月数)', '取得価額', '備忘価額(会計)', '税務 耐用年数', '開催場所', '償却累計', '未償却残高']
for i, t in enumerate(fa_cols, 1):
    c = wf.cell(2, i, t); c.fill = HDR; c.font = HFONT
FAC = len(fa_cols) + 1
for j, mth in enumerate(MONTHS):
    c = wf.cell(2, FAC + j, mth); c.fill = HDR; c.font = HFONT; c.number_format = MON
for w, col in zip([9, 24, 14, 6, 11, 14, 9, 13, 9, 9, 8, 13, 13], 'ABCDEFGHIJKLM'): wf.column_dimensions[col].width = w
for j in range(len(MONTHS)): wf.column_dimensions[L(FAC + j)].width = 12
wf.freeze_panes = wf.cell(3, FAC).coordinate
assets = []
if FA_CSV:
    import re as _re
    for rr in csv.reader(open(FA_CSV, encoding='cp932')):
        if len(rr) < 45 or rr[1] != '0' or rr[0] != '200': continue
        life = rr[34]; m_ = _re.match(r'(\d+)(年|ヶ月)', life)
        n_ = int(m_.group(1)) * (12 if m_.group(2) == '年' else 1)
        if rr[5] == 'リース資産' and n_ < 12: n_ = 60   # 入力ミス（5ヶ月）→ 60ヶ月に修正（2026-11-29 ユーザー指示）
        d_ = rr[26] or rr[25]
        assets.append((rr[2], rr[3], rr[5], float(rr[24] or 1), dt.date(int(d_[:4]), int(d_[4:6]), int(d_[6:8])), rr[33], n_,
                       int(rr[37]), int(rr[44] or 0), rr[30]))
FA_FIRST = 3; FA_LAST = FA_FIRST + max(len(assets), 1) + 29
for k in range(FA_LAST - FA_FIRST + 1):
    r = FA_FIRST + k
    if k < len(assets):
        for c, v in enumerate(assets[k], 1): wf.cell(r, c, v)
        wf.cell(r, 11, 'カフェ')
    for c in range(1, 12): wf.cell(r, c).fill = INP
    wf.cell(r, 5).number_format = DATE; wf.cell(r, 8).number_format = NUM
    wf.cell(r, 12, f'=IF(H{r}="","",SUM({L(FAC)}{r}:{L(FAC + len(MONTHS) - 1)}{r}))').number_format = NUM
    wf.cell(r, 13, f'=IF(H{r}="","",H{r}-L{r})').number_format = NUM
    for j in range(len(MONTHS)):
        col = L(FAC + j)
        kk = f'((YEAR({col}$2)-YEAR($E{r}))*12+MONTH({col}$2)-MONTH($E{r})+1)'
        cum = lambda x: f'IF({x}>=$G{r},$H{r}-$I{r},ROUNDDOWN($H{r}*{x}/$G{r},0))'
        f_ = f'=IF(OR($H{r}="",{kk}<1,{kk}>$G{r}),0,{cum(kk)}-IF({kk}-1<1,0,{cum('(' + kk + '-1)')}))'
        wf.cell(r, FAC + j, f_).number_format = NUM
dvp2 = DataValidation(type='list', formula1='"カフェ,POPUP"', allow_blank=True); wf.add_data_validation(dvp2); dvp2.add(f'K{FA_FIRST}:K{FA_LAST}')
FA_KAMOKU = []
for a in assets:
    if a[2] not in FA_KAMOKU: FA_KAMOKU.append(a[2])
F_ = "'07_固定資産'!"

# ---------------- 06_全データ ----------------
wa = wb.create_sheet('06_全データ')
wa['A1'] = '名探偵コナンダイナー 費用計上一覧（全データ：固定資産・リース含む）'; wa['A1'].font = Font(bold=True, size=14)
wa['A2'] = '費用項目ごとの月別計上額（按分・全額計上）。仕入明細・販売実績・設定の変更（開催期間・同時開催・追加発注）に連動して自動で変わります。単位：円（税抜）'
E_ = "'05_月別計上'!"
def mcols(ws, row, first=6):
    for j, mth in enumerate(MONTHS):
        c = ws.cell(row, first + j, mth); c.fill = HDR; c.font = HFONT; c.number_format = MON
    c = ws.cell(row, first + len(MONTHS), '合計'); c.fill = HDR; c.font = HFONT
for w, col in zip([10, 22, 22, 14, 14], 'ABCDE'): wa.column_dimensions[col].width = w
for j in range(len(MONTHS) + 1): wa.column_dimensions[L(6 + j)].width = 12
row = 4
wa.cell(row, 1, '【1】費用項目別（全開催場所の合計）').font = Font(bold=True); row += 1
for i, t in enumerate(['大分類', '中分類', '計上方法', '発生額（税抜）', '未計上残高'], 1):
    c = wa.cell(row, i, t); c.fill = HDR; c.font = HFONT
mcols(wa, row); row += 1
items = []
for r in master:
    if (r[0], r[1]) not in items: items.append((r[0], r[1]))
first_item = row
items = [x for x in items if x != ('固定資産', '減価償却')]
for d_ in data:   # 仕入データにあってマスタに無い 大分類×中分類（例: 販管費／デザイン費＝開業費）も行を作る
    if d_[6] and d_[7] and (d_[6], d_[7]) not in items and d_[6] != '固定資産':
        pos = max([i for i, x in enumerate(items) if x[0] == d_[6]] or [len(items) - 1]) + 1
        items.insert(pos, (d_[6], d_[7]))
ext = []
for b_ in big:
    if b_ == '固定資産': continue
    pos = max(i for i, x in enumerate(items) if x[0] == b_) + 1
    ext.append((pos, (b_, '（上記以外の中分類）')))
for pos, it in sorted(ext, reverse=True): items.insert(pos, it)
for big_, mid in items:
    wa.cell(row, 1, big_); wa.cell(row, 2, mid)
    used_m = ','.join(f'IF(COUNTIFS({P}$G:$G,$A{row},{P}$H:$H,$B{row},{P}$L:$L,"{m_[0]}",{P}$E:$E,"<>")>0,"{m_[0]}","")' for m_ in methods if m_[1] != '対象外')
    wa.cell(row, 3, f'=IF(_xlfn.TEXTJOIN("／",TRUE,{used_m})<>"",_xlfn.TEXTJOIN("／",TRUE,{used_m}),IFERROR(INDEX(M_計上方法,MATCH(A{row}&"|"&B{row}&"|",M_キー,0)),""))')   # 実際に使っている計上方法を表示（2026-12-03）
    wa.cell(row, 4, f"=SUMIFS({P}$E:$E,{P}$G:$G,A{row},{P}$H:$H,B{row},{P}$M:$M,\"<>対象外\",{P}$M:$M,\"<>RY実績\")").number_format = NUM
    wa.cell(row, 5, f'=D{row}-{L(6 + len(MONTHS))}{row}').number_format = NUM
    if mid == '（上記以外の中分類）':
        first_b = row
        while first_b - 1 >= first_item and wa.cell(first_b - 1, 1).value == big_: first_b -= 1
        wa.cell(row, 3, '仕入明細の追加中分類（自動）')
        wa.cell(row, 4, f"=SUMIFS({P}$E:$E,{P}$G:$G,A{row},{P}$M:$M,\"<>対象外\",{P}$M:$M,\"<>RY実績\")-SUM(D{first_b}:D{row - 1})").number_format = NUM
        for j in range(len(MONTHS)):
            col = L(8 + j)
            wa.cell(row, 6 + j, f'=SUMIFS({E_}{col}$3:{col}${LAST},{E_}$B$3:$B${LAST},$A{row})-SUM({L(6 + j)}{first_b}:{L(6 + j)}{row - 1})').number_format = NUM
        wa.cell(row, 6 + len(MONTHS), f'=SUM(F{row}:{L(5 + len(MONTHS))}{row})').number_format = NUM
        row += 1
        continue
    for j in range(len(MONTHS)):
        col = L(8 + j)
        wa.cell(row, 6 + j, f'=SUMIFS({E_}{col}$3:{col}${LAST},{E_}$B$3:$B${LAST},$A{row},{E_}$C$3:$C${LAST},$B{row})').number_format = NUM
    wa.cell(row, 6 + len(MONTHS), f'=SUM(F{row}:{L(5 + len(MONTHS))}{row})').number_format = NUM
    row += 1
# 販売RY（売上から自動計算）
ry_rows = []
MGD = lambda c5: f'SUMIFS({E_}{c5}$3:{c5}${LAST},{E_}$F$3:$F${LAST},"RY充当")'
EXC = lambda c5: f'({E_}{c5}${RYT}-{MGD(c5)})'
# （2026-12-03）飲食・予約の5%RYは仮仕入として在庫計上・期間按分。売上×料率の自動計上行は廃止
fa_rows = []
for km in FA_KAMOKU:
    wa.cell(row, 1, '固定資産'); wa.cell(row, 2, f'減価償却（{km}）'); wa.cell(row, 3, '固定資産台帳（会計）')
    wa.cell(row, 4, f'=SUMIFS({F_}$H:$H,{F_}$C:$C,"{km}")').number_format = NUM
    wa.cell(row, 5, f'=D{row}-{L(6 + len(MONTHS))}{row}').number_format = NUM
    for j in range(len(MONTHS)):
        wa.cell(row, 6 + j, f'=SUMIFS({F_}{L(FAC + j)}${FA_FIRST}:{L(FAC + j)}${FA_LAST},{F_}$C${FA_FIRST}:$C${FA_LAST},"{km}")').number_format = NUM
    wa.cell(row, 6 + len(MONTHS), f'=SUM(F{row}:{L(5 + len(MONTHS))}{row})').number_format = NUM
    fa_rows.append(row); row += 1
last_item = row - 1
for c, t in ((1, '合計'),):
    wa.cell(row, c, t).font = Font(bold=True)
wa.cell(row, 4, f'=SUM(D{first_item}:D{last_item})').number_format = NUM
wa.cell(row, 5, f'=SUM(E{first_item}:E{last_item})').number_format = NUM
for j in range(len(MONTHS) + 1):
    col = L(6 + j); c = wa.cell(row, 6 + j, f'=SUM({col}{first_item}:{col}{last_item})'); c.number_format = NUM; c.font = Font(bold=True)
total_row = row; row += 1
ref_rows = []
wa.cell(row, 1, '検算（05_月別計上の合計＋固定資産 との差 = 0 ならOK）')
for j in range(len(MONTHS)):
    col = L(8 + j); acol = L(6 + j)
    wa.cell(row, 6 + j, f'={acol}{total_row}-SUM({E_}{col}$3:{col}${LAST})' + ''.join(f'-{acol}{x}' for x in ry_rows) + f'-SUM({F_}{L(FAC + j)}${FA_FIRST}:{L(FAC + j)}${FA_LAST})').number_format = NUM
row += 1
ref_rows.append(row); wa.cell(row, 1, '参考：POS・予約者数からの販売RY試算（売上×5%。仮仕入との比較用）')
for j in range(len(MONTHS)):
    wa.cell(row, 6 + j, f'={E_}{L(8 + j)}${RYT}').number_format = NUM
row += 1
ref_rows.append(row); wa.cell(row, 1, '参考：仮仕入（版権元販売RY）の発生額（在庫計上・期間按分）')
for j in range(len(MONTHS)):
    wa.cell(row, 6 + j, f'={E_}{L(8 + j)}${RYT + 1}').number_format = NUM
row += 1
ref_rows.append(row); wa.cell(row, 1, '参考：ロイヤリティ在庫残高（MG＋版権使用料＋版権元製造RY＋仮仕入・月末）＝発生累計−按分累計')
for j in range(len(MONTHS)):
    col = L(8 + j); acol = L(6 + j)
    paid = '+'.join(f'SUMIFS({P}$E:$E,{P}$H:$H,"{h}",{P}$M:$M,"期間",{P}$B:$B,"<="&EOMONTH({acol}$5,0))' for h in ('MG', '版権使用料', '版権元製造RY', '版権元販売RY'))
    used = f'SUMPRODUCT((({E_}$C$3:$C${LAST}="MG")+({E_}$C$3:$C${LAST}="版権使用料")+({E_}$C$3:$C${LAST}="版権元製造RY")+({E_}$C$3:$C${LAST}="版権元販売RY"))*({E_}$F$3:$F${LAST}="期間")*{E_}$H$3:{col}${LAST})'
    wa.cell(row, 6 + j, f'={paid}-{used}').number_format = NUM
row += 2
# 【2】開催場所別
wa.cell(row, 1, '【2】開催場所別（「両方」は 05_月別計上 のカフェ比率で配分 ※比率は仮）').font = Font(bold=True); row += 1
for i, t in enumerate(['開催場所', '大分類', '', '', ''], 1):
    c = wa.cell(row, i, t); c.fill = HDR; c.font = HFONT
mcols(wa, row); row += 1
place_info = []
place_hdr = row - 1
for place in ('カフェ', 'POPUP'):
    start = row
    fa_prow = None
    for big_ in big:
        wa.cell(row, 1, place); wa.cell(row, 2, big_)
        for j in range(len(MONTHS)):
            col = L(8 + j); rng = f'{E_}{col}$3:{col}${LAST}'
            own = f'SUMIFS({rng},{E_}$B$3:$B${LAST},$B{row},{E_}$E$3:$E${LAST},$A{row})'
            both = f'SUMIFS({rng},{E_}$B$3:$B${LAST},$B{row},{E_}$E$3:$E${LAST},"両方")'
            ratio = f'{E_}{col}${RAT}' if place == 'カフェ' else f'(1-{E_}{col}${RAT})'
            f_ = f'=ROUND({own}+{both}*{ratio},0)'
            if place == 'カフェ':  # カフェ側は 両方の端数を吸収（合計を一致させる）
                f_ = f'={own}+{both}-ROUND({both}*(1-{E_}{col}${RAT}),0)'
            wa.cell(row, 6 + j, f_).number_format = NUM
        wa.cell(row, 6 + len(MONTHS), f'=SUM(F{row}:{L(5 + len(MONTHS))}{row})').number_format = NUM
        row += 1
    if place == 'カフェ':
        for rr_, src_ in zip(ry_rows, ['飲食', '予約']):
            wa.cell(row, 1, place); wa.cell(row, 2, f'{src_} 販売RY')
            for j in range(len(MONTHS) + 1):
                wa.cell(row, 6 + j, f'={L(6 + j)}{rr_}').number_format = NUM
            row += 1
    if fa_rows:   # 固定資産（開催場所列で振り分け。現状はすべてカフェ）
        fa_prow = row
        wa.cell(row, 1, place); wa.cell(row, 2, '固定資産 減価償却')
        for j in range(len(MONTHS)):
            wa.cell(row, 6 + j, f'=SUMIFS({F_}{L(FAC + j)}${FA_FIRST}:{L(FAC + j)}${FA_LAST},{F_}$K${FA_FIRST}:$K${FA_LAST},"{place}")').number_format = NUM
        wa.cell(row, 6 + len(MONTHS), f'=SUM(F{row}:{L(5 + len(MONTHS))}{row})').number_format = NUM
        row += 1
    place_info.append((place, start, fa_prow, row))
    wa.cell(row, 1, f'{place} 計').font = Font(bold=True)
    for j in range(len(MONTHS) + 1):
        col = L(6 + j); c = wa.cell(row, 6 + j, f'=SUM({col}{start}:{col}{row - 1})'); c.number_format = NUM; c.font = Font(bold=True)
    row += 1
wa.freeze_panes = 'F6'

# ---------------- 08_データ_固定資産無し / 09_会計事務所提出のみ ----------------
W_ = "'06_全データ'!"
# 会計事務所提出用は 計上開始月（開業月 2026年11月）から表示。7〜10月（開業前）の発生分は11月に含める（2026-12-03）
K0 = MONTHS.index(dt.date(2026, 11, 1))
AM = MONTHS[K0:]
NC = len(AM) + 1   # 月数＋合計列
def hdr_row(ws, row, titles):
    for i, t in enumerate(titles, 1):
        c = ws.cell(row, i, t); c.fill = HDR; c.font = HFONT
    for j, mth in enumerate(AM):
        c = ws.cell(row, 6 + j, mth); c.fill = HDR; c.font = HFONT; c.number_format = MON
    c = ws.cell(row, 6 + len(AM), '合計'); c.fill = HDR; c.font = HFONT
    ws.cell(row - 1, 6, '※2026年11月 = 開業前（7〜10月）発生分＋11月分').font = Font(color='C00000')
def mref(src, j, flow=True):   # ①の月列 j → 06 の列（11月列は 7〜11月の合計）
    if j == 0 and flow: return f'=SUM({W_}{L(6)}{src}:{L(6 + K0)}{src})'
    return f'={W_}{L(6 + K0 + j)}{src}'
def setup(ws, title, note):
    ws['A1'] = title; ws['A1'].font = Font(bold=True, size=14)
    ws['A2'] = note
    for w, col in zip([10, 30, 22, 14, 14], 'ABCDE'): ws.column_dimensions[col].width = w
    for j in range(NC): ws.column_dimensions[L(6 + j)].width = 12
    ws.freeze_panes = 'F6'
def ref(ws, r, src, cols_ae=True):
    for c in (range(1, 6) if cols_ae else ()):
        ws.cell(r, c, f'=IF({W_}{L(c)}{src}="","",{W_}{L(c)}{src})')
        if c in (4, 5): ws.cell(r, c).number_format = NUM
    for j in range(len(AM)): ws.cell(r, 6 + j, mref(src, j)).number_format = NUM
    ws.cell(r, 6 + len(AM), f'=SUM({L(6)}{r}:{L(5 + len(AM))}{r})').number_format = NUM
w1 = wb.create_sheet('08_データ_固定資産無し')
setup(w1, '名探偵コナンダイナー 費用計上一覧（データ：固定資産・リースを除く）',
      '06_全データ から固定資産（減価償却）・リース資産を除いた費用項目ごとの月別計上額。計上開始月（2026年11月）から表示し、開業前の7〜10月に発生した分は11月に含める。06 に連動して自動で変わります。単位：円（税抜）')
r1 = 4
w1.cell(r1, 1, '【1】費用項目別（全開催場所の合計・固定資産・リースを除く）').font = Font(bold=True); r1 += 1
hdr_row(w1, r1, ['大分類', '中分類', '計上方法', '発生額（税抜）', '未計上残高']); r1 += 1
f1_first = r1
for src in range(first_item, last_item + 1):
    if src in fa_rows: continue
    ref(w1, r1, src); r1 += 1
f1_last = r1 - 1
w1.cell(r1, 1, '合計').font = Font(bold=True)
for c in [4, 5] + list(range(6, 6 + NC)):
    cc = w1.cell(r1, c, f'=SUM({L(c)}{f1_first}:{L(c)}{f1_last})'); cc.number_format = NUM; cc.font = Font(bold=True)
f1_total = r1; r1 += 1
for src in ref_rows:
    w1.cell(r1, 1, f'={W_}A{src}')
    for j in range(len(AM)): w1.cell(r1, 6 + j, mref(src, j, flow=(src != ref_rows[-1]))).number_format = NUM   # 最後の行（前払RY残高）は残高なので合算しない
    r1 += 1
r1 += 1
w1.cell(r1, 1, '【2】開催場所別（固定資産・リースを除く。「両方」は 05_月別計上 のカフェ比率で配分 ※比率は仮）').font = Font(bold=True); r1 += 1
hdr_row(w1, r1, ['開催場所', '大分類', '', '', '']); r1 += 1
p1_tot = {}
p1_start = {}
for place, st, fa_prow, ptot in place_info:
    s1 = r1
    p1_start[place] = r1
    for src in range(st, ptot):
        if src == fa_prow: continue
        ref(w1, r1, src); r1 += 1
    w1.cell(r1, 1, f'{place} 計').font = Font(bold=True)
    for j in range(NC):
        cc = w1.cell(r1, 6 + j, f'=SUM({L(6 + j)}{s1}:{L(6 + j)}{r1 - 1})'); cc.number_format = NUM; cc.font = Font(bold=True)
    p1_tot[place] = r1; r1 += 1
w1.cell(r1, 1, '開催場所 合計').font = Font(bold=True)
for j in range(NC):
    cc = w1.cell(r1, 6 + j, '=' + '+'.join(f'{L(6 + j)}{x}' for x in p1_tot.values())); cc.number_format = NUM; cc.font = Font(bold=True)
r1 += 1
w1.cell(r1, 1, '検算（【1】合計 − 【2】開催場所合計 = 0 ならOK）')
for j in range(NC): w1.cell(r1, 6 + j, f'={L(6 + j)}{f1_total}-{L(6 + j)}{r1 - 1}').number_format = NUM

w2 = wb.create_sheet('09_会計事務所提出のみ')
O1 = "'08_データ_固定資産無し'!"
setup(w2, '名探偵コナンダイナー 費用計上一覧（会計事務所提出用）',
      '08_データ_固定資産無し の合計値（【1】大分類別・【2】開催場所別）。固定資産・リース・販管費（賃料を含む）を除いた原価のみ。2026年11月は開業前（7〜10月）発生分を含む。単位：円（税抜）')
r2 = 4
w2.cell(r2, 1, '【1】大分類別 合計').font = Font(bold=True); r2 += 1
hdr_row(w2, r2, ['大分類', '', '', '発生額（税抜）', '未計上残高']); r2 += 1
s2 = r2
for b_ in [x for x in big if x not in ('固定資産', '販管費')]:   # 会計事務所提出は原価のみ（販管費・賃料は含めない。2026-12-03）
    w2.cell(r2, 1, b_)
    for c in [4, 5] + list(range(6, 6 + NC)):
        rng = f'{O1}{L(c)}${f1_first}:{L(c)}${f1_last}'
        w2.cell(r2, c, f'=SUMIFS({rng},{O1}$A${f1_first}:$A${f1_last},$A{r2})').number_format = NUM
    r2 += 1
w2.cell(r2, 1, '合計').font = Font(bold=True)
for c in [4, 5] + list(range(6, 6 + NC)):
    cc = w2.cell(r2, c, f'=SUM({L(c)}{s2}:{L(c)}{r2 - 1})'); cc.number_format = NUM; cc.font = Font(bold=True)
t2 = r2; r2 += 1
w2.cell(r2, 1, '検算（08 の合計 − 08 の販管費 との差 = 0 ならOK）')
for c in [4, 5] + list(range(6, 6 + NC)):
    rng = f'{O1}{L(c)}${f1_first}:{L(c)}${f1_last}'
    w2.cell(r2, c, f'={L(c)}{t2}-({O1}{L(c)}{f1_total}-SUMIFS({rng},{O1}$A${f1_first}:$A${f1_last},"販管費"))').number_format = NUM
r2 += 2
w2.cell(r2, 1, '【2】開催場所別 合計（販管費を除く）').font = Font(bold=True); r2 += 1
hdr_row(w2, r2, ['開催場所', '', '', '', '']); r2 += 1
s2b = r2
for place, row_ in p1_tot.items():
    w2.cell(r2, 1, place)
    for j in range(NC):
        rng = f'{O1}{L(6 + j)}${p1_start[place]}:{L(6 + j)}${row_ - 1}'
        w2.cell(r2, 6 + j, f'={O1}{L(6 + j)}{row_}-SUMIFS({rng},{O1}$B${p1_start[place]}:$B${row_ - 1},"販管費")').number_format = NUM
    r2 += 1
w2.cell(r2, 1, '合計').font = Font(bold=True)
for j in range(NC):
    cc = w2.cell(r2, 6 + j, f'=SUM({L(6 + j)}{s2b}:{L(6 + j)}{r2 - 1})'); cc.number_format = NUM; cc.font = Font(bold=True)
wa.cell(row + 1, 1, '注記：販管費は按分せず計上月に全額。3カ月按分は 初月日割り（休業日除く）＋翌月から3か月を各月の暦日数で取り崩し（最終月で端数調整）。'
                     '在庫計上・販売数分・製造RY型は 03_仕入明細 の連動指標・総数量 と 04_販売実績 から計算。対象外・重複削除は計上しない。')
wb._sheets = [x for x in wb._sheets if x.title not in ('07_固定資産', '08_データ_固定資産無し', '09_会計事務所提出のみ')] + [wb['07_固定資産'], wb['08_データ_固定資産無し'], wb['09_会計事務所提出のみ']]
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print('saved', OUT, 'rows', len(data))
