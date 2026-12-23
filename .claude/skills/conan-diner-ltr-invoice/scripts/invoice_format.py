"""請求書フォーマット（v10）を作るモジュール。

シート構成：基本情報（入力）／売上計算（上代×掛率）／請求書／請求書（控）／受領書（サインバック用）。
請求書は基本情報から全自動で反映。明細は1ページ目15行、16行目以降は2〜3ページ目（最大65行）。

使い方：
    from invoice_format import build_workbook
    build_workbook("out.xlsx", data)      # data は下の DATA_KEYS を参照（空なら空欄の様式）
"""
import sys
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.pagebreak import Break, RowBreak
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageDraw, ImageFont

import tempfile

DATA_KEYS = """date, no, deliv, due（日付は "YYYY/MM/DD" 文字列）, subject,
cust, cust_zip, cust_addr, cust_bldg, cust_person, me, me_reg, me_reg_name,
bank, branch, acct_type, acct_no, acct_name, note, sales_name,
manual=[(品名, 税区分, 数量, None, 単価), ...], products=[(JAN, 品目コード, 商品名, 税区分, 上代税抜, 数量), ...]"""

FONT = "メイリオ"
ACC = "245B5B"
TINT = "E6EFEE"
GRAY = "6B6B6B"
INPUT = "FFF8DC"

thin = Side(style="thin", color="8A9A9A")
med = Side(style="medium", color=ACC)
hair = Side(style="hair", color="9AA7A7")
dash = Side(style="dashed", color="9AA7A7")

YEN = '"¥"#,##0;-"¥"#,##0;"¥"0'
NUM = '#,##0;-#,##0;""'
NUMZ = '#,##0_ ;-#,##0_ ;0_ '          # 税率別内訳：0 も同じ位置に揃える
DATE = 'yyyy"年"m"月"d"日"'

L = Alignment(horizontal="left", vertical="center", indent=1)
L0 = Alignment(horizontal="left", vertical="center")
NAME_L = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)          # 長い社名は縮小して収める
NAME_B = Alignment(horizontal="left", vertical="bottom", shrink_to_fit=True)
LW = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
LT = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
C = Alignment(horizontal="center", vertical="center")
CW = Alignment(horizontal="center", vertical="center", wrap_text=True)
R = Alignment(horizontal="right", vertical="center", indent=1)
R0 = Alignment(horizontal="right", vertical="center")

TAXES = ["10%", "軽減8%", "非課税", "不課税"]
TAX_LIST = '"' + ",".join(TAXES) + '"'


def f(size=10, bold=False, color="222222"):
    return Font(name=FONT, size=size, bold=bold, color=color)


def put(ws, rng, value=None, font=None, align=None, fill=None, fmt=None):
    a = rng.split(":")[0]
    if ":" in rng:
        ws.merge_cells(rng)
    c = ws[a]
    if value is not None:
        c.value = value
    c.font = font or f()
    c.alignment = align or Alignment(vertical="center")
    if fill:
        for row in (ws[rng] if ":" in rng else [[c]]):
            for x in row:
                x.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        c.number_format = fmt
    return c


def box(ws, rng, side=thin, inner=None):
    rows = ws[rng]
    n, m = len(rows), len(rows[0])
    for i, row in enumerate(rows):
        for j, c in enumerate(row):
            c.border = Border(left=side if j == 0 else inner, right=side if j == m - 1 else inner,
                              top=side if i == 0 else inner, bottom=side if i == n - 1 else inner)


def underline(ws, rng, side):
    for row in ws[rng]:
        for c in row:
            c.border = Border(bottom=side)


def section(ws, r, text, last="H"):
    put(ws, f"B{r}:{last}{r}", text, f(11, True, "FFFFFF"), L, fill=ACC)
    ws.row_dimensions[r].height = 22


# ---------------------------------------------------------------------
# 明細の行数（請求書）
# ---------------------------------------------------------------------
P1_FIRST, P1_N = 23, 15                 # 1ページ目
CONT_N = 25                             # 2ページ目以降 1ページあたり
CONT_PAGES = 2                          # 続きページ数（最大）
MAX_ITEMS = P1_N + CONT_N * CONT_PAGES  # 65
MANUAL_N = MAX_ITEMS - 2                # 売上連動2行を除いた手入力行 63

INFO = "基本情報"
CALC = "売上計算"
BI = f"{INFO}!"
CI = f"{CALC}!"
REF = {}
LAYOUT = {}


# =====================================================================
# 基本情報
# =====================================================================
def build_info(ws, sample):
    ws.sheet_view.showGridLines = False
    for k, v in {"A": 2, "B": 22, "C": 30, "D": 10, "E": 8, "F": 8, "G": 13, "H": 46}.items():
        ws.column_dimensions[k].width = v

    put(ws, "B2:H2", "基本情報", f(18, True, ACC), L0)
    put(ws, "B3:H3", "黄色のセルに入力すると「請求書」「請求書（控）」に自動で反映されます。"
        "請求書シートは直接触らなくてOKです。", f(9, color=GRAY), L0)
    ws.row_dimensions[2].height = 30

    def field(r, key, label, value=None, fmt=None, note=None):
        put(ws, f"B{r}", label, f(10), L, fill=TINT)
        put(ws, f"C{r}:G{r}", value, f(10), L, fill=INPUT, fmt=fmt)
        box(ws, f"B{r}:G{r}", thin, hair)
        if note:
            put(ws, f"H{r}", note, f(8, color=GRAY), L)
        REF[key] = f"$C${r}"

    def fixed(r, label, value, fmt=None):
        put(ws, f"B{r}", label, f(9, color=GRAY), L, fill=TINT)
        put(ws, f"C{r}:G{r}", value, f(9, color=GRAY), L, fmt=fmt)
        box(ws, f"B{r}:G{r}", thin, hair)

    s = sample
    d = lambda t: datetime.strptime(t, "%Y/%m/%d") if t else None

    # ---- 設定 ----
    section(ws, 5, "■ 設定")
    field(6, "mode", "金額の扱い", "税抜",
          note="税抜：上代(税抜)×掛率で請求し消費税を上乗せ / 税込：上代(税込)×掛率で請求（内税）")
    field(7, "rate", "売上からの掛率", 0.2, fmt="0%", note="上代 × この率 = 請求額（例：20%）")
    field(8, "method", "請求額の算出方法", "商品ごと積上げ",
          note="商品ごと積上げ：各商品の掛率単価×数量の合計 / 上代総額から：上代総額×掛率")
    fixed(9, "端数処理", "商品の金額：四捨五入　／　消費税：切り捨て")
    r = 10
    for lab, v in [("10%", 0.10), ("軽減8%", 0.08), ("非課税", 0), ("不課税", 0)]:
        fixed(r, f"税率 {lab}", v, fmt="0%")
        REF["rate_" + lab] = f"$C${r}"
        r += 1
    put(ws, "H12", "非課税：土地の貸付・保険料など法律で非課税とされるもの", f(8, color=GRAY), L)
    put(ws, "H13", "不課税：立替金・実費精算・寄付など、そもそも消費税の対象外のもの", f(8, color=GRAY), L)
    dv_mode = DataValidation(type="list", formula1='"税抜,税込"', allow_blank=False)
    dv_meth = DataValidation(type="list", formula1='"商品ごと積上げ,上代総額から"', allow_blank=False)
    ws.add_data_validation(dv_mode); ws.add_data_validation(dv_meth)
    dv_mode.add("C6"); dv_meth.add("C8")

    # ---- 請求書情報 ----
    section(ws, 15, "■ 請求書情報（毎回変わるもの）")
    field(16, "date", "請求日", d(s.get("date")), fmt="yyyy/m/d", note="例：2026/10/31")
    field(17, "no", "請求書番号", s.get("no"), fmt="@")
    field(18, "deliv", "納品日", d(s.get("deliv")), fmt="yyyy/m/d")
    field(19, "due", "お支払期限", d(s.get("due")), fmt="yyyy/m/d")
    field(20, "subject", "件名", s.get("subject"))
    ws.row_dimensions[21].height = 4

    # ---- 宛先 ----
    section(ws, 23, "■ 宛先（請求先）")
    field(24, "cust", "会社名", s.get("cust"), note="「御中」は自動で付きます")
    field(25, "cust_zip", "〒", s.get("cust_zip"), fmt="@", note="例：100-0001（〒マークは不要）")
    field(26, "cust_addr", "住所", s.get("cust_addr"), note="都道府県から番地まで")
    field(27, "cust_bldg", "建物名・部屋番号", s.get("cust_bldg"))
    field(28, "cust_person", "ご担当者", s.get("cust_person"), note="任意。「様」は自動で付きます（空欄なら表示なし）")

    # ---- 発行者 ----
    section(ws, 30, "■ 発行者（自社）")
    field(31, "me", "社名・屋号", s.get("me"), note="社印（角印）は印刷後に押印します（画像は入れていません）")
    field(32, "me_reg", "登録番号", s.get("me_reg"), fmt="@",
          note="適格請求書発行事業者の登録番号（T＋13桁）。請求書に常に表示されます")
    field(33, "me_reg_name", "登録番号の名義", s.get("me_reg_name"),
          note="任意。登録番号が他社名義のとき（例：株式会社エルティーアール）。「登録番号：社名」の下に番号を表示")
    for r in range(34, 39):
        ws.row_dimensions[r].height = 4

    # ---- 振込先 ----
    section(ws, 39, "■ お振込先")
    field(40, "bank", "銀行名", s.get("bank"), note="例：○○銀行（コード：0000）")
    field(41, "branch", "支店名", s.get("branch"), note="例：○○支店（店番号：000）")
    field(42, "acct_type", "口座種別", s.get("acct_type", "普通"))
    field(43, "acct_no", "口座番号", s.get("acct_no"), fmt="@")
    field(44, "acct_name", "口座名義", s.get("acct_name"))
    dv_t = DataValidation(type="list", formula1='"普通,当座"', allow_blank=True)
    ws.add_data_validation(dv_t); dv_t.add("C42")

    # ---- 備考 ----
    section(ws, 46, "■ 備考")
    put(ws, "B47:G49", s.get("note", "恐れ入りますが、振込手数料は貴社にてご負担くださいますようお願い申し上げます。"),
        f(10), LT, fill=INPUT)
    box(ws, "B47:G49", thin)
    REF["note"] = "$B$47"

    # ---- 売上連動の明細 ----
    section(ws, 51, "■ 売上連動の明細（「売上計算」シートの金額が自動で入ります）")
    field(52, "sales_name", "品名（共通部分）", s.get("sales_name"),
          note="例：○○展（会場名）→ 請求書には「○○展（会場名）　課税10%商品」のように表示")
    ws.row_dimensions[53].height = 4
    put(ws, "B54", "10%対象 請求額", f(10), L, fill=TINT)
    put(ws, "C54:G54", f"={CI}$N$6", f(10, True), R, fmt=YEN)
    put(ws, "B55", "軽減8%対象 請求額", f(10), L, fill=TINT)
    put(ws, "C55:G55", f"={CI}$N$7", f(10, True), R, fmt=YEN)
    box(ws, "B54:G55", thin, hair)
    put(ws, "H54", "← 売上計算シートから自動（触らない）", f(8, color=GRAY), L)

    # ---- 手入力明細 ----
    mf = 59
    section(ws, mf - 2, f"■ その他の明細（手入力：交通費・業務委託料など／{MANUAL_N}行まで）")
    for col, t in [(f"B{mf-1}:C{mf-1}", "品名 / 内容"), (f"D{mf-1}", "税区分"), (f"E{mf-1}:F{mf-1}", "数量"),
                   (f"G{mf-1}", "単価")]:
        put(ws, col, t, f(9, True, "FFFFFF"), C, fill=ACC)
    put(ws, f"H{mf-1}", "品名の中で改行（Alt+Enter / Mac:Option+Enter）すると2行で表示", f(8, color=GRAY), L)
    dv_tax = DataValidation(type="list", formula1=TAX_LIST, allow_blank=True)
    ws.add_data_validation(dv_tax)
    manual = s.get("manual", [])
    for i in range(MANUAL_N):
        r = mf + i
        row = manual[i] if i < len(manual) else (None,) * 5
        put(ws, f"B{r}:C{r}", row[0], f(9), LW, fill=INPUT)
        put(ws, f"D{r}", row[1], f(9), C, fill=INPUT)
        put(ws, f"E{r}:F{r}", row[2], f(9), R, fill=INPUT, fmt=NUM)
        put(ws, f"G{r}", row[4], f(9), R, fill=INPUT, fmt=NUM)
        dv_tax.add(f"D{r}")
        ws.row_dimensions[r].height = 24
    ml = mf + MANUAL_N - 1
    box(ws, f"B{mf}:G{ml}", thin, hair)

    # ---- 請求書に載る明細（自動・確認用） ----
    rf = ml + 4
    rl = rf + MAX_ITEMS - 1
    section(ws, rf - 2, "■ 請求書に載る明細（自動・確認用／触らない）")
    for col, t in [(f"B{rf-1}:C{rf-1}", "品名 / 内容"), (f"D{rf-1}", "税区分"), (f"E{rf-1}:F{rf-1}", "数量"),
                   (f"G{rf-1}", "単価"), (f"H{rf-1}", "表示順")]:
        put(ws, col, t, f(9, True, "FFFFFF"), C, fill=GRAY)
    name = REF["sales_name"]
    for i, (lab, amt) in enumerate([("10%", "$C$54"), ("軽減8%", "$C$55")]):
        r = rf + i
        put(ws, f"B{r}:C{r}", f'=IF({amt}=0,"",TRIM({name}&"　課税{"10%" if lab == "10%" else "8%"}商品"))', f(9), LW)
        put(ws, f"D{r}", f'=IF(B{r}="","","{lab}")', f(9), C)
        put(ws, f"E{r}:F{r}", f'=IF(B{r}="","",1)', f(9), R, fmt=NUM)
        put(ws, f"G{r}", f'=IF(B{r}="","",{amt})', f(9), R, fmt=NUM)
    for i in range(MANUAL_N):
        r = rf + 2 + i
        m = mf + i
        put(ws, f"B{r}:C{r}", f'=IF(B{m}="","",B{m})', f(9), LW)
        for col, rng_, al, fm in [("D", f"D{r}", C, None), ("E", f"E{r}:F{r}", R, NUM), ("G", f"G{r}", R, NUM)]:
            put(ws, rng_, f'=IF(OR($B{m}="",{col}{m}=""),"",{col}{m})', f(9), al, fmt=fm)
    for i in range(MAX_ITEMS):
        r = rf + i
        put(ws, f"H{r}", f'=IF(B{r}="","",COUNT(H${rf-1}:H{r-1})+1)', f(9, color=GRAY), C)
        ws.row_dimensions[r].height = 20
    box(ws, f"B{rf}:H{rl}", thin, hair)

    cnt_r = rl + 2
    put(ws, f"B{cnt_r}", "明細の行数", f(10, True), L, fill=TINT)
    put(ws, f"C{cnt_r}:G{cnt_r}", f"=COUNT(H{rf}:H{rl})", f(10, True), L)
    put(ws, f"B{cnt_r+1}", "請求書のページ数", f(10, True), L, fill=TINT)
    put(ws, f"C{cnt_r+1}:G{cnt_r+1}",
        f'=IF(C{cnt_r}<={P1_N},1,{P1_N and 1}+ROUNDUP((C{cnt_r}-{P1_N})/{CONT_N},0))', f(10, True), L)
    box(ws, f"B{cnt_r}:G{cnt_r+1}", thin, hair)
    put(ws, f"H{cnt_r}", f"1ページ目は{P1_N}行、2ページ目以降は1ページ{CONT_N}行（最大{MAX_ITEMS}行）", f(8, color=GRAY), L)
    put(ws, f"H{cnt_r+1}", "16行目以降があると請求書が自動で2ページ目以降に続きます", f(8, color=GRAY), L)
    REF["count"] = f"$C${cnt_r}"
    LAYOUT.update(raw_first=rf, raw_last=rl)

    ws.freeze_panes = "A4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_properties.tabColor = "E0B000"


# =====================================================================
# 売上計算
# =====================================================================
P_FIRST, P_N = 14, 300
P_LAST = P_FIRST + P_N - 1


def build_calc(ws, sample):
    ws.sheet_view.showGridLines = False
    for k, v in {"A": 2, "B": 5, "C": 16, "D": 12, "E": 32, "F": 9, "G": 12, "H": 12, "I": 8,
                 "J": 13, "K": 13, "L": 12, "M": 13, "N": 14}.items():
        ws.column_dimensions[k].width = v

    mode, rate, method = BI + REF["mode"], BI + REF["rate"], BI + REF["method"]
    r10, r8 = BI + REF["rate_10%"], BI + REF["rate_軽減8%"]

    put(ws, "B2:N2", "売上計算（上代 × 掛率）", f(18, True, ACC), L0)
    put(ws, "B3:N3", '="掛率："&TEXT(' + rate + ',"0%")&"　／　計算基準：上代（"&' + mode +
        '&"）　／　請求額の算出方法："&' + method + '&"　／　端数：商品の金額は四捨五入　※設定は「基本情報」シート"',
        f(9, color=GRAY), L0)
    ws.row_dimensions[2].height = 30

    hdr = [("B5:D5", "税区分"), ("E5", "点数（数量計）"), ("F5:G5", "上代総額（税抜）"), ("H5:I5", "上代総額（税込）"),
           ("J5", "①商品ごと積上げ"), ("K5", "②上代総額×掛率"), ("L5", "差額（①−②）"), ("M5", "判定"),
           ("N5", "請求書へ反映")]
    for rng_, t in hdr:
        put(ws, rng_, t, f(9, True, "FFFFFF"), CW, fill=ACC)
    ws["N5"].fill = PatternFill("solid", fgColor="B5651D")
    ws.row_dimensions[5].height = 30
    T = f"$F${P_FIRST}:$F${P_LAST}"
    rng = lambda col: f"${col}${P_FIRST}:${col}${P_LAST}"
    for r, lab in [(6, "10%"), (7, "軽減8%")]:
        if lab == "10%":
            cond = lambda col: f"(SUM({rng(col)})-SUMIF({T},\"軽減8%\",{rng(col)}))"
        else:
            cond = lambda col: f"SUMIF({T},\"軽減8%\",{rng(col)})"
        put(ws, f"B{r}:D{r}", lab, f(10, True), C)
        put(ws, f"E{r}", "=" + cond("I"), f(10), R, fmt=NUMZ)
        put(ws, f"F{r}:G{r}", "=" + cond("J"), f(10), R, fmt=NUMZ)
        put(ws, f"H{r}:I{r}", "=" + cond("K"), f(10), R, fmt=NUMZ)
        put(ws, f"J{r}", "=" + cond("M"), f(10, True), R, fmt=NUMZ)
        put(ws, f"K{r}", f'=ROUND(IF({mode}="税込",H{r},F{r})*{rate},0)', f(10, True), R, fmt=NUMZ)
        put(ws, f"L{r}", f"=J{r}-K{r}", f(10), R, fmt=NUMZ)
        put(ws, f"M{r}", f'=IF(L{r}=0,"一致","不一致")', f(10, True), C)
        put(ws, f"N{r}", f'=IF({method}="上代総額から",K{r},J{r})', f(11, True, "B5651D"), R, fmt=NUMZ)
    put(ws, "B8:D8", "合計", f(10, True), C, fill=TINT)
    for col in ("E", "F", "H", "J", "K", "L", "N"):
        end = {"F": "G", "H": "I"}.get(col)
        put(ws, f"{col}8:{end}8" if end else f"{col}8", f"={col}6+{col}7", f(10, True), R, fill=TINT, fmt=NUMZ)
    put(ws, "M8", '=IF(AND(M6="一致",M7="一致"),"一致","不一致")', f(10, True), C, fill=TINT)
    box(ws, "B5:N8", thin, hair)
    put(ws, "B9:N9", "※ ①は各商品の「掛率単価（四捨五入）×数量」の合計、②は上代総額に掛率を掛けて四捨五入した金額。"
        "単価で丸めるため差額が出ることがあります。どちらを請求に使うかは「基本情報」の「請求額の算出方法」で選びます。",
        f(8, color=GRAY), Alignment(wrap_text=True, vertical="top"))
    ws.row_dimensions[9].height = 26
    for c in ("M6", "M7", "M8"):
        ws.conditional_formatting.add(c, FormulaRule(formula=[f'{c}="不一致"'],
                                      font=Font(color="C00000", bold=True), fill=PatternFill("solid", fgColor="FDE2E2")))
        ws.conditional_formatting.add(c, FormulaRule(formula=[f'{c}="一致"'],
                                      font=Font(color="1E7B34", bold=True), fill=PatternFill("solid", fgColor="E3F4E6")))

    put(ws, "B10:N10", "※ 上代（税込）は 上代（税抜）×（1＋税率）を切り捨てで自動計算。税区分が空欄の商品は10%として集計します。",
        f(8, color=GRAY), L0)
    put(ws, "B11:N11", "■ 商品明細（黄色の列に入力。JAN・品目コードは文字として入力されるので先頭の0も消えません）",
        f(10, True, ACC), L0)
    heads = ["No.", "JAN", "品目コード", "商品名", "税区分", "上代\n（税抜）", "上代\n（税込）", "数量",
             "上代計\n（税抜）", "上代計\n（税込）"]
    for col, t in zip("BCDEFGHIJK", heads):
        put(ws, f"{col}13", t, f(9, True, "FFFFFF"), CW, fill=ACC)
    put(ws, "L13", '="掛率単価"&CHAR(10)&"（"&TEXT(' + rate + ',"0%")&"）"', f(9, True, "FFFFFF"), CW, fill=ACC)
    put(ws, "M13", "掛率金額\n（単価×数量）", f(9, True, "FFFFFF"), CW, fill=ACC)
    put(ws, "N13", "上代計×掛率\n（参考）", f(9, True, "FFFFFF"), CW, fill=GRAY)
    put(ws, "L12:N12", '="基準：上代（"&' + mode + '&"）"', f(8, color=GRAY), Alignment(horizontal="right"))
    ws.row_dimensions[13].height = 32

    dv = DataValidation(type="list", formula1='"10%,軽減8%"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"F{P_FIRST}:F{P_LAST}")
    prods = sample.get("products", [])
    for i in range(P_N):
        r = P_FIRST + i
        p = prods[i] if i < len(prods) else (None,) * 6
        put(ws, f"B{r}", f'=IF(AND(E{r}="",G{r}=""),"",ROW()-{P_FIRST-1})', f(9, color=GRAY), C)
        put(ws, f"C{r}", p[0], f(9), L0, fill=INPUT, fmt="@")
        put(ws, f"D{r}", p[1], f(9), L0, fill=INPUT, fmt="@")
        put(ws, f"E{r}", p[2], f(9), L0, fill=INPUT)
        put(ws, f"F{r}", p[3], f(9), C, fill=INPUT)
        put(ws, f"G{r}", p[4], f(9), R, fill=INPUT, fmt=NUM)
        # 税込上代 = 消費税計算 → 切り捨て
        put(ws, f"H{r}", f'=IF(G{r}="","",ROUNDDOWN(ROUND(G{r}*(1+IF(F{r}="軽減8%",{r8},{r10})),6),0))',
            f(9), R, fmt=NUM)
        put(ws, f"I{r}", p[5], f(9), R, fill=INPUT, fmt=NUM)
        put(ws, f"J{r}", f'=IF(OR(G{r}="",I{r}=""),"",G{r}*I{r})', f(9), R, fmt=NUM)
        put(ws, f"K{r}", f'=IF(OR(H{r}="",I{r}=""),"",H{r}*I{r})', f(9), R, fmt=NUM)
        # 商品の金額 → 四捨五入
        put(ws, f"L{r}", f'=IF(G{r}="","",ROUND(IF({mode}="税込",H{r},G{r})*{rate},0))', f(9, True), R, fmt=NUM)
        put(ws, f"M{r}", f'=IF(OR(L{r}="",I{r}=""),"",L{r}*I{r})', f(9, True), R, fmt=NUM)
        put(ws, f"N{r}", f'=IF(OR(J{r}="",K{r}=""),"",IF({mode}="税込",K{r},J{r})*{rate})', f(9, color=GRAY), R,
            fmt='#,##0.00;-#,##0.00;""')
    box(ws, f"B{P_FIRST}:N{P_LAST}", thin, hair)

    ws.freeze_panes = f"C{P_FIRST}"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "13:13"
    ws.sheet_properties.tabColor = "E0B000"


# =====================================================================
# 請求書 / 請求書（控）
# =====================================================================
def ref(key):
    return BI + REF[key]


def txt(key, prefix="", suffix=""):
    c = ref(key)
    p = f'"{prefix}"&' if prefix else ""
    s = f'&"{suffix}"' if suffix else ""
    return f'=IF({c}="","",{p}{c}{s})'


def seal_png():
    """社印（角印）を重ねる位置の目安画像（薄い点線＋「印」）。実際の印影画像に差し替える。"""
    path = os.path.join(tempfile.mkdtemp(), "seal_guide.png")
    S = 240
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    col = (200, 90, 90, 150)
    step, w = 14, 4
    for x in range(6, S - 6, step * 2):
        for y in (6, S - 7):
            d.line([(x, y), (min(x + step, S - 6), y)], fill=col, width=w)
    for y in range(6, S - 6, step * 2):
        for x in (6, S - 7):
            d.line([(x, y), (x, min(y + step, S - 6))], fill=col, width=w)
    font = None
    for fp in ("/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf", "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",
               "C:/Windows/Fonts/meiryo.ttc", "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc"):
        if os.path.exists(fp):
            font = ImageFont.truetype(fp, 120)
            break
    if font is not None:
        d.text((S / 2, S / 2), "印", font=font, fill=(200, 90, 90, 110), anchor="mm")
    im.save(path)
    return path


def item_row(ws, r, k, stripe, last):
    rf, rl = LAYOUT["raw_first"], LAYOUT["raw_last"]
    order = f"{BI}$H${rf}:$H${rl}"

    def pick(col):
        return f'=IFERROR(INDEX({BI}${col}${rf}:${col}${rl},MATCH({k},{order},0)),"")'

    st = TINT if stripe else None
    ws.row_dimensions[r].height = 25
    put(ws, f"B{r}", f'=IF(C{r}="","",{k})', f(9), C, fill=st)
    put(ws, f"C{r}:D{r}", pick("B"), f(9), LW, fill=st)
    put(ws, f"E{r}", pick("D"), f(9), C, fill=st)
    put(ws, f"F{r}:G{r}", pick("E"), f(9), R, fill=st, fmt=NUM)
    put(ws, f"H{r}", pick("G"), f(9), R, fill=st, fmt=NUM)
    # 明細金額（商品の金額）→ 四捨五入
    put(ws, f"I{r}", f'=IF(OR(F{r}="",H{r}=""),"",ROUND(F{r}*H{r},0))', f(9), R, fill=st, fmt=NUM)
    for col in "BCDEFGHI":
        left = thin if col == "B" else (None if col in ("D", "G") else hair)
        right = thin if col == "I" else (None if col in ("C", "F") else hair)
        ws[f"{col}{r}"].border = Border(left=left, right=right, top=hair, bottom=thin if last else hair)


def item_header(ws, r):
    for rng_, t in [(f"B{r}", "No."), (f"C{r}:D{r}", "品名 / 内容"), (f"E{r}", "税区分"), (f"F{r}:G{r}", "数量"),
                    (f"H{r}", "単価"), (f"I{r}", "金額")]:
        put(ws, rng_, t, f(9, True, "FFFFFF"), C, fill=ACC)
    box(ws, f"B{r}:I{r}", thin, Side(style="thin", color="FFFFFF"))
    ws.row_dimensions[r].height = 20


def build_invoice(ws, title, seal):
    ws.sheet_view.showGridLines = False
    widths = {"A": 2, "B": 4.5, "C": 11, "D": 34, "E": 10, "F": 7, "G": 3, "H": 12.5, "I": 14.5, "J": 2}
    for k, v in widths.items():
        ws.column_dimensions[k].width = round(v * LAYOUT.get("wf", 1), 2)

    # ---------------- 1ページ目 ----------------
    ws.row_dimensions[1].height = 8
    put(ws, "B2:D2", title, f(24, True, ACC), Alignment(horizontal="left", vertical="bottom"))
    put(ws, "B3:D3", "INVOICE" + ("  (COPY)" if "控" in title else ""), f(9, False, GRAY), L0)
    underline(ws, "B4:D4", med)
    for r, lab, key, fmt in [(2, "請求日", "date", DATE), (3, "請求書番号", "no", "@"), (4, "納品日", "deliv", DATE)]:
        put(ws, f"E{r}:F{r}", lab, f(9, True, "FFFFFF"), C, fill=ACC)
        put(ws, f"G{r}:I{r}", txt(key), f(10), L, fmt=fmt)
        box(ws, f"E{r}:I{r}", thin)
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = ws.row_dimensions[4].height = 19
    ws.row_dimensions[5].height = ws.row_dimensions[6].height = 6
    ws.row_dimensions[7].height = 10

    # 宛先
    put(ws, "B8:D8", txt("cust", suffix="　御中"), f(15, True), NAME_L)
    underline(ws, "B8:D8", Side(style="medium", color="222222"))
    ws.row_dimensions[8].height = 30
    put(ws, "B9:D9", txt("cust_zip", prefix="〒"), f(9), L0)
    put(ws, "B10:D10", txt("cust_addr"), f(9), L0)
    put(ws, "B11:D11", txt("cust_bldg"), f(9), L0)
    put(ws, "B12:D12", txt("cust_person", suffix="　様"), f(9), L0)
    for r in range(9, 13):
        underline(ws, f"B{r}:D{r}", dash)
    put(ws, "B14:D14", "下記の通りご請求申し上げます。", f(10), L0)

    # 発行者：社名のみ（右端に社印を重ねる）。登録番号は入力時のみ表示
    put(ws, "F8:I8", txt("me"), f(13, True), NAME_B)
    underline(ws, "F8:I8", Side(style="thin", color="222222"))
    put(ws, "F9:I9", f'="登録番号："&IF({ref("me_reg_name")}="",{ref("me_reg")},{ref("me_reg_name")})', f(9), L0)
    put(ws, "F10:I10", f'=IF({ref("me_reg_name")}="","","　　　　　"&{ref("me_reg")})', f(9), L0)
    for r in range(9, 15):
        ws.row_dimensions[r].height = 15
    if seal:  # 社印の目安画像（既定では入れない：角印は印刷後に押印）
        img = XLImage(seal)
        img.width = img.height = 68
        ws.add_image(img, "I8")
    ws.row_dimensions[15].height = 10

    # 件名
    put(ws, "B16:C16", "件名", f(9, True, ACC), L0)
    put(ws, "D16:I16", txt("subject"), f(11, True), L0)
    underline(ws, "B16:I16", hair)
    ws.row_dimensions[16].height = 20
    ws.row_dimensions[17].height = 4
    ws.row_dimensions[18].height = 8

    # ご請求金額 + お支払期限（期限はここ1か所のみ）
    put(ws, "B19:C20", "ご請求金額", f(10, True, "FFFFFF"), CW, fill=ACC)
    put(ws, "D19:F20", "=I41", f(20, True, ACC), C, fmt='"¥"#,##0" -"')
    put(ws, "G19:H20", "お支払期限", f(9, True, ACC), C, fill=TINT)
    put(ws, "I19:I20", txt("due"), f(10, True), C, fmt="yyyy/m/d")
    box(ws, "B19:I20", med)
    ws.row_dimensions[19].height = ws.row_dimensions[20].height = 18
    ws.row_dimensions[21].height = 8

    # 明細（1ページ目 15行）
    item_header(ws, 22)
    item_ranges = []
    for i in range(P1_N):
        item_row(ws, P1_FIRST + i, i + 1, i % 2 == 1, i == P1_N - 1)
    item_ranges.append((P1_FIRST, P1_FIRST + P1_N - 1))
    cnt = ref("count")
    ws.row_dimensions[38].height = 14

    # ---------------- 2ページ目以降（明細の続き） ----------------
    P1_END = 52
    row = P1_END + 1
    page_ends = [P1_END]
    k = P1_N + 1
    for p in range(CONT_PAGES):
        ws.row_dimensions[row].height = 8
        put(ws, f"B{row+1}:D{row+1}", title + "（明細の続き）", f(14, True, ACC), Alignment(vertical="bottom"))
        put(ws, f"E{row+1}:I{row+1}", f'=IF({ref("no")}="","","請求書番号：" & {ref("no")})', f(9), R0)
        ws.row_dimensions[row + 1].height = 26
        put(ws, f"B{row+2}:I{row+2}", f'=IF({ref("cust")}="","",{ref("cust")}&"　御中")&IF(AND({ref("cust")}<>"",{ref("subject")}<>""),"　／　","")&{ref("subject")}', f(9, color=GRAY), L0)
        underline(ws, f"B{row+2}:I{row+2}", med)
        ws.row_dimensions[row + 2].height = 18
        ws.row_dimensions[row + 3].height = 8
        item_header(ws, row + 4)
        first = row + 5
        for i in range(CONT_N):
            item_row(ws, first + i, k, i % 2 == 1, i == CONT_N - 1)
            k += 1
        last = first + CONT_N - 1
        item_ranges.append((first, last))
        nxt = P1_N + CONT_N * (p + 1)
        ws.row_dimensions[last + 1].height = 14
        row = last + 2
        page_ends.append(last + 1)

    I_rngs = [f"$I${a}:$I${b}" for a, b in item_ranges]
    E_rngs = [f"$E${a}:$E${b}" for a, b in item_ranges]

    # 小計・消費税・合計（右側 F:I）
    for r, lab, fml in [(39, "小計（税抜）", "=G48"), (40, "消費税", "=I48"), (41, "合計（税込）", "=G48+I48")]:
        bold = r == 41
        put(ws, f"F{r}:H{r}", lab, f(10, bold, "FFFFFF" if bold else ACC), R, fill=ACC if bold else TINT)
        put(ws, f"I{r}", fml, f(11 if bold else 10, bold), R, fmt=YEN)
        box(ws, f"F{r}:I{r}", thin)
        ws.row_dimensions[r].height = 20

    # 税率別内訳（右側 F:I、合計欄と幅を揃える／消費税：切り捨て）
    put(ws, "F42:I42", "税率別内訳", f(9, True, ACC), Alignment(vertical="bottom"))
    for rng_, t in [("F43", "税区分"), ("G43:H43", "対象額（税抜）"), ("I43", "消費税")]:
        put(ws, rng_, t, f(8, True, "FFFFFF"), C, fill=ACC)
    mode = ref("mode")
    for r, lab in zip(range(44, 48), TAXES):
        rate = ref("rate_" + lab)
        s = "(" + "+".join(f'SUMIF({e},"{lab}",{i_})' for e, i_ in zip(E_rngs, I_rngs)) + ")"
        put(ws, f"F{r}", lab, f(8), C)
        put(ws, f"I{r}", f'=IF({mode}="税込",ROUNDDOWN(ROUND({s}*{rate}/(1+{rate}),6),0),'
                         f'ROUNDDOWN(ROUND({s}*{rate},6),0))', f(8), R0, fmt=NUMZ)
        put(ws, f"G{r}:H{r}", f'=IF({mode}="税込",{s}-I{r},{s})', f(8), R0, fmt=NUMZ)
    put(ws, "F48", "合計", f(8, True), C, fill=TINT)
    put(ws, "G48:H48", "=SUM(G44:H47)", f(8, True), R0, fill=TINT, fmt=NUMZ)
    put(ws, "I48", "=SUM(I44:I47)", f(8, True), R0, fill=TINT, fmt=NUMZ)
    box(ws, "F43:I48", thin, hair)
    put(ws, "F49:I49", "※「軽減8%」は軽減税率（8%）対象品目です。", f(7, color=GRAY), Alignment(horizontal="right", vertical="center"))
    for r in range(39, 49):          # お振込先と右側の行の高さを揃える
        ws.row_dimensions[r].height = 18
    ws.row_dimensions[49].height = 14

    # お振込先
    put(ws, "B39:D39", "お振込先", f(10, True, "FFFFFF"), L, fill=ACC)
    for r, lab, key in [(40, "銀行名", "bank"), (41, "支店名", "branch"), (42, "口座種別", "acct_type"),
                        (43, "口座番号", "acct_no"), (44, "口座名義", "acct_name")]:
        put(ws, f"B{r}:C{r}", lab, f(9, False, ACC), L, fill=TINT)
        put(ws, f"D{r}", txt(key), f(9), L)
    box(ws, "B39:D44", thin, hair)

    # 備考（全幅）
    ws.row_dimensions[50].height = 8
    put(ws, "B51:I51", "備考", f(9, True, ACC), Alignment(vertical="bottom"))
    put(ws, "B52:I52", f'=IF({BI}{REF["note"]}="","",{BI}{REF["note"]})', f(9), LT)
    box(ws, "B52:I52", thin)
    ws.row_dimensions[51].height = 15
    ws.row_dimensions[52].height = 40

    # ---------------- 印刷設定 ----------------
    ws.row_breaks = RowBreak()
    for e in page_ends[:-1]:
        ws.row_breaks.append(Break(id=e))
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.page_setup.scale = LAYOUT["scale"]
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.page_margins.header = ws.page_margins.footer = 0.2
    ws.oddFooter.center.text = "&P / &N"
    ws.oddFooter.center.size = 8
    ws.oddFooter.center.font = FONT
    # 印刷範囲：明細の行数に応じて 1〜3ページを自動で切り替え
    ends = page_ends
    cond = f"IF({BI}{REF['count']}<={P1_N},{ends[0]}"
    for p in range(1, CONT_PAGES):
        cond += f",IF({BI}{REF['count']}<={P1_N + CONT_N * p},{ends[p]}"
    cond += f",{ends[-1]}" + ")" * CONT_PAGES
    q = f"'{ws.title}'"
    LAYOUT.setdefault("print_areas", []).append(
        (ws.title, f"OFFSET({q}!$A$1,0,0,{cond},10)", ends))


# =====================================================================
# 受領書（サインバック用）
# =====================================================================
def item_row_receipt(ws, r, k, stripe, last):
    rf, rl = LAYOUT["raw_first"], LAYOUT["raw_last"]
    order = f"{BI}$H${rf}:$H${rl}"

    def pick(col):
        return f'=IFERROR(INDEX({BI}${col}${rf}:${col}${rl},MATCH({k},{order},0)),"")'

    st = TINT if stripe else None
    ws.row_dimensions[r].height = 25
    put(ws, f"B{r}", f'=IF(C{r}="","",{k})', f(9), C, fill=st)
    put(ws, f"C{r}:D{r}", pick("B"), f(9), LW, fill=st)
    put(ws, f"E{r}", pick("D"), f(9), C, fill=st)
    put(ws, f"F{r}:G{r}", pick("E"), f(9), R, fill=st, fmt=NUM)
    # 金額（税抜）＝数量×単価（四捨五入）。請求書の明細金額と同じ
    q, p = pick("E")[1:], pick("G")[1:]
    put(ws, f"H{r}:I{r}", f'=IFERROR(ROUND({q}*{p},0),"")', f(9), R, fill=st, fmt=NUM)
    for col in "BCDEFGHI":
        left = thin if col == "B" else (hair if col in ("C", "E", "F", "H") else None)
        right = thin if col == "I" else (hair if col in ("B", "D", "E", "G") else None)
        ws[f"{col}{r}"].border = Border(left=left, right=right, top=hair, bottom=thin if last else hair)


def item_header_receipt(ws, r):
    for rng_, t in [(f"B{r}", "No."), (f"C{r}:D{r}", "品名 / 内容"), (f"E{r}", "税区分"), (f"F{r}:G{r}", "数量"),
                    (f"H{r}:I{r}", "金額（税抜）")]:
        put(ws, rng_, t, f(9, True, "FFFFFF"), C, fill=ACC)
    box(ws, f"B{r}:I{r}", thin, Side(style="thin", color="FFFFFF"))
    ws.row_dimensions[r].height = 20


def build_receipt(ws, title="受領書", invoice_sheet="請求書"):
    """請求書と同じ明細で受領書を作る。先方が受領日・署名・受領印を入れて返送する（サインバック）。"""
    ws.sheet_view.showGridLines = False
    widths = {"A": 2, "B": 4.5, "C": 11, "D": 34, "E": 10, "F": 7, "G": 3, "H": 12.5, "I": 14.5, "J": 2}
    for k, v in widths.items():
        ws.column_dimensions[k].width = round(v * LAYOUT.get("wf", 1), 2)

    # ---------------- 1ページ目 ----------------
    ws.row_dimensions[1].height = 8
    put(ws, "B2:D2", title, f(24, True, ACC), Alignment(horizontal="left", vertical="bottom"))
    put(ws, "B3:D3", "RECEIPT", f(9, False, GRAY), L0)
    underline(ws, "B4:D4", med)
    for r, lab, key, fmt in [(2, "請求書番号", "no", "@"), (3, "請求日", "date", DATE), (4, "納品日", "deliv", DATE)]:
        put(ws, f"E{r}:F{r}", lab, f(9, True, "FFFFFF"), C, fill=ACC)
        put(ws, f"G{r}:I{r}", txt(key), f(10), L, fmt=fmt)
        box(ws, f"E{r}:I{r}", thin)
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = ws.row_dimensions[4].height = 19
    ws.row_dimensions[5].height = ws.row_dimensions[6].height = 6
    ws.row_dimensions[7].height = 10

    # 宛先＝請求書の発行者（返送先）
    put(ws, "B8:D8", txt("me", suffix="　御中"), f(15, True), NAME_L)
    underline(ws, "B8:D8", Side(style="medium", color="222222"))
    ws.row_dimensions[8].height = 30
    put(ws, "B9:D9", f'="登録番号："&IF({ref("me_reg_name")}="",{ref("me_reg")},{ref("me_reg_name")})', f(9, color=GRAY), L0)
    put(ws, "B10:D10", f'=IF({ref("me_reg_name")}="","","　　　　　"&{ref("me_reg")})', f(9, color=GRAY), L0)

    # 受領者＝請求先（先方）
    put(ws, "F8:I8", txt("cust"), f(13, True), NAME_B)
    underline(ws, "F8:I8", Side(style="thin", color="222222"))
    put(ws, "F9:I9", txt("cust_zip", prefix="〒"), f(9), L0)
    put(ws, "F10:I10", txt("cust_addr"), f(9), L0)
    put(ws, "F11:I11", txt("cust_bldg"), f(9), L0)
    put(ws, "F12:I12", txt("cust_person"), f(9), L0)
    for r in range(9, 15):
        ws.row_dimensions[r].height = 15
    put(ws, "B14:D14", "下記の請求書を受領いたしました。", f(10), L0)
    ws.row_dimensions[15].height = 10

    # 件名
    put(ws, "B16:C16", "件名", f(9, True, ACC), L0)
    put(ws, "D16:I16", txt("subject"), f(11, True), L0)
    underline(ws, "B16:I16", hair)
    ws.row_dimensions[16].height = 20
    ws.row_dimensions[17].height = 4
    ws.row_dimensions[18].height = 8

    # ご請求金額（請求書シートの合計）＋お支払期限
    put(ws, "B19:C20", "ご請求金額\n（税込）", f(10, True, "FFFFFF"), CW, fill=ACC)
    put(ws, "D19:F20", f"='{invoice_sheet}'!I41", f(20, True, ACC), C, fmt='"¥"#,##0" -"')
    put(ws, "G19:H20", "お支払期限", f(9, True, ACC), C, fill=TINT)
    put(ws, "I19:I20", txt("due"), f(10, True), C, fmt="yyyy/m/d")
    box(ws, "B19:I20", med)
    ws.row_dimensions[19].height = ws.row_dimensions[20].height = 18
    ws.row_dimensions[21].height = 8

    # 明細（1ページ目 15行）
    item_header_receipt(ws, 22)
    for i in range(P1_N):
        item_row_receipt(ws, P1_FIRST + i, i + 1, i % 2 == 1, i == P1_N - 1)
    ws.row_dimensions[38].height = 14

    # 受領確認欄
    # 左下：金額の内訳（税抜・消費税・税込）。請求書の小計・消費税・合計と連動
    put(ws, "B39:D39", "金額の内訳", f(9, True, "FFFFFF"), L, fill=ACC)
    for r0, lab, cell, bold in [(40, "小計（税抜）", "I39", False), (42, "消費税", "I40", False), (44, "合計（税込）", "I41", True)]:
        put(ws, f"B{r0}:C{r0+1}", lab, f(9, True, ACC), C, fill=TINT)
        put(ws, f"D{r0}:D{r0+1}", f"='{invoice_sheet}'!{cell}", f(11 if bold else 10, bold), R, fmt='"¥"#,##0')
    box(ws, "B40:D45", thin, hair)
    put(ws, "F39:I39", "受領確認欄（ご記入または社判のうえ、ご返送ください）", f(9, True, "FFFFFF"), L, fill=ACC)
    ws.row_dimensions[39].height = 20
    # 印鑑のない会社もあるため受領印の枠は設けない。貴社名・ご所属・ご氏名は手書きでも社判でもよいよう、
    # 枠の幅いっぱい（約69mm×30mm）の空欄にする（社判の一般的な大きさ 約60〜70mm×20〜25mm が入る）
    put(ws, "F40:G41", "受領日", f(9, True, ACC), C, fill=TINT)
    put(ws, "H40:I41", "　　年　　月　　日", f(10), C)
    put(ws, "F42:I42", "貴社名・ご所属・ご氏名（ご記入または社判）", f(8, True, ACC), L, fill=TINT)
    put(ws, "F43:I47", None, f(10), C)
    box(ws, "F40:I47", thin, hair)
    for r in range(40, 42):
        ws.row_dimensions[r].height = 20
    ws.row_dimensions[42].height = 16
    for r in range(43, 48):
        ws.row_dimensions[r].height = 22
    ws.row_dimensions[48].height = 8
    put(ws, "B49:I49", "※ お手数ですが、受領日をご記入のうえ、貴社名・ご所属・ご氏名のご記入または社判の押印をして、本書をPDF等でご返送くださいますようお願いいたします。",
        f(8, color=GRAY), R0)
    put(ws, "B50:I50", f'=IF({ref("me")}="","","ご返送先：" & {ref("me")})', f(8, color=GRAY), R0)
    ws.row_dimensions[49].height = ws.row_dimensions[50].height = 16
    ws.row_dimensions[51].height = ws.row_dimensions[52].height = 4

    # ---------------- 2ページ目以降（明細の続き） ----------------
    P1_END = 52
    row = P1_END + 1
    page_ends = [P1_END]
    k = P1_N + 1
    for p in range(CONT_PAGES):
        ws.row_dimensions[row].height = 8
        put(ws, f"B{row+1}:D{row+1}", title + "（明細の続き）", f(14, True, ACC), Alignment(vertical="bottom"))
        put(ws, f"E{row+1}:I{row+1}", f'=IF({ref("no")}="","","請求書番号：" & {ref("no")})', f(9), R0)
        ws.row_dimensions[row + 1].height = 26
        put(ws, f"B{row+2}:I{row+2}", f'=IF({ref("me")}="","",{ref("me")}&"　御中")&IF(AND({ref("me")}<>"",{ref("subject")}<>""),"　／　","")&{ref("subject")}', f(9, color=GRAY), L0)
        underline(ws, f"B{row+2}:I{row+2}", med)
        ws.row_dimensions[row + 2].height = 18
        ws.row_dimensions[row + 3].height = 8
        item_header_receipt(ws, row + 4)
        first = row + 5
        for i in range(CONT_N):
            item_row_receipt(ws, first + i, k, i % 2 == 1, i == CONT_N - 1)
            k += 1
        last = first + CONT_N - 1
        ws.row_dimensions[last + 1].height = 14
        row = last + 2
        page_ends.append(last + 1)

    # ---------------- 印刷設定（請求書と同じ） ----------------
    ws.row_breaks = RowBreak()
    for e in page_ends[:-1]:
        ws.row_breaks.append(Break(id=e))
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.page_setup.scale = LAYOUT["scale"]
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.page_margins.header = ws.page_margins.footer = 0.2
    ws.oddFooter.center.text = "&P / &N"
    ws.oddFooter.center.size = 8
    ws.oddFooter.center.font = FONT
    cond = f"IF({BI}{REF['count']}<={P1_N},{page_ends[0]}"
    for p in range(1, CONT_PAGES):
        cond += f",IF({BI}{REF['count']}<={P1_N + CONT_N * p},{page_ends[p]}"
    cond += f",{page_ends[-1]}" + ")" * CONT_PAGES
    q = f"'{ws.title}'"
    LAYOUT.setdefault("print_areas", []).append(
        (ws.title, f"OFFSET({q}!$A$1,0,0,{cond},10)", page_ends))


def page1_height(ws):
    return sum((ws.row_dimensions[r].height or 15) for r in range(1, 53))


# =====================================================================
# A4縦：印刷可能 約 537pt × 777pt（余白込み）。1ページ目が収まる倍率を計算
COLW = 2 + 4.5 + 11 + 34 + 10 + 7 + 3 + 12.5 + 14.5 + 2
width_pt = (COLW * 7 + 5) * 0.75
def _use_names(info, calc, quote=False):
    """基本情報／売上計算のシート名を切り替える（追加の請求書セット用）"""
    global INFO, CALC, BI, CI
    INFO, CALC = info, calc
    BI = f"'{info}'!" if quote else f"{info}!"
    CI = f"'{calc}'!" if quote else f"{calc}!"


def _add_set(wb, label, sample, seal):
    """同じブックに別の請求書セット（基本情報・売上計算・請求書・控・受領書）を追加する。
    シート名は「請求書（label）」のように付く。用紙上の表題は「請求書」「受領書」のまま。"""
    REF.clear()
    _use_names(f"基本情報（{label}）", f"売上計算（{label}）", quote=True)
    try:
        build_info(wb.create_sheet(INFO), sample)
        wb[INFO]["B2"].value = f"基本情報（{label}）"
        build_calc(wb.create_sheet(CALC), sample)
        inv = wb.create_sheet(f"請求書（{label}）")
        build_invoice(inv, "請求書", seal)
        cp = wb.create_sheet(f"請求書（控）（{label}）")
        build_invoice(cp, "請求書（控）", seal)
        rc = wb.create_sheet(f"受領書（{label}）")
        build_receipt(rc, "受領書", invoice_sheet=inv.title)
    finally:
        _use_names("基本情報", "売上計算")


def build_workbook(OUT, sample=None, static_print_rows=None, extra_sets=None, seal_guide=False):
    """OUT に請求書ブックを保存する。static_print_rows は検証用（LibreOfficeは数式の印刷範囲に非対応）。
    extra_sets=[(ラベル, sample), ...] で、同じブックに別宛・別内容の請求書セットをシートで追加する。"""
    sample = sample or {}
    REF.clear(); LAYOUT.clear()
    _use_names("基本情報", "売上計算")
    wb = Workbook()
    ws_info = wb.active
    ws_info.title = INFO
    build_info(ws_info, sample)
    build_calc(wb.create_sheet(CALC), sample)
    seal = seal_png() if seal_guide else None
    # 1ページ目の高さから倍率を決め、その倍率で横幅いっぱいになるよう列幅を広げる
    LAYOUT["scale"] = 100
    tmp = Workbook().active
    build_invoice(tmp, "請求書", seal)
    h = page1_height(tmp)
    scale = int(760 / h * 100)
    LAYOUT["scale"] = scale
    LAYOUT["wf"] = 512 / (width_pt * scale / 100)
    LAYOUT["print_areas"] = []
    inv = wb.create_sheet("請求書")
    build_invoice(inv, "請求書", seal)
    cp = wb.create_sheet("請求書（控）")
    build_invoice(cp, "請求書（控）", seal)
    rc = wb.create_sheet("受領書")
    build_receipt(rc)
    for label, extra in (extra_sets or []):
        _add_set(wb, label, extra or {}, seal)

    for idx, (title, formula, ends) in enumerate(LAYOUT["print_areas"]):
        ws = wb[title]
        sid = wb.sheetnames.index(title)
        if static_print_rows:
            formula = f"'{title}'!$A$1:$J${static_print_rows}"
        ws.defined_names["_xlnm.Print_Area"] = DefinedName("_xlnm.Print_Area", localSheetId=sid, attr_text=formula)

    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(OUT)
    return OUT
