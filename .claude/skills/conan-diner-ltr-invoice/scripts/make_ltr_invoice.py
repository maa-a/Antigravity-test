"""LTRの清算書ブックから「委員会 → 株式会社エルティーアール」宛の月次請求書を作る。

1. 清算書⑦まとめの「本グッズ販売手数料（20%）」を、清算書の集計・POSデータから計算し直して照合する
2. 一致すれば、請求書フォーマット（invoice_format.py）に明細を入れて xlsx を保存する
3. 小計・消費税（10%・1回切り捨て）・合計を表示する

例：
  python make_ltr_invoice.py 清算書.xlsx \
      --extra "プレオープン貸切料（終日貸し切り）最低保証額\\n2026年11月24日／最大受け入れ数102名|646000" \
      --subject "「名探偵コナンダイナー」本グッズ販売手数料・プレオープン貸切料"
"""
import argparse
import datetime as dt
import os
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP, ROUND_DOWN, ROUND_UP

from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from invoice_format import build_workbook  # noqa: E402

# 集計シートの区分名 → 請求書の品名
CATEGORIES = [
    ("物販", "物販（本グッズ）の20%", "物販（本グッズ）販売手数料"),
    ("スーベニア", "スーベニア（販売用）の20%", "スーベニア（販売用）販売手数料"),
    ("POPUP催事物販", "物販（POPUP催事）の20%", "物販（POPUP催事）販売手数料"),
    ("POPUP催事スーベニア", "スーベニア（POPUP催事）の20%", "スーベニア（POPUP催事）販売手数料"),
]
DEFAULT_NOTE = "恐れ入りますが、振込手数料は貴社にてご負担くださいますようお願い申し上げます。"


def to_date(v):
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)):
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=int(v))).date()
    return None


def round_by(x, how):
    q = {"切捨て": ROUND_DOWN, "切り捨て": ROUND_DOWN, "切上げ": ROUND_UP, "切り上げ": ROUND_UP}.get(how, ROUND_HALF_UP)
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=q))


def find_label(ws, text, col=None):
    """セルの値が text と一致する最初のセルを返す"""
    for row in ws.iter_rows():
        for c in row:
            if c.value == text and (col is None or c.column_letter == col):
                return c
    return None


def right_of(ws, cell, n=1):
    return ws.cell(row=cell.row, column=cell.column + n).value


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("settlement", help="LTRの清算書ブック（xlsx）")
    ap.add_argument("--out", help="出力先（既定：請求書_LTR_YYYY年M月分.xlsx）")
    ap.add_argument("--extra", action="append", default=[],
                    help='追加明細 "品名|税抜金額[|税区分]"。品名内の \\n は改行。複数可')
    ap.add_argument("--subject", help="件名（「 YYYY年M月分」は自動で付く）")
    ap.add_argument("--note", action="append", default=[], help="備考に追加する行（複数可）")
    ap.add_argument("--no", default="", help="請求書番号")
    ap.add_argument("--date", help="請求日 YYYY/MM/DD（既定：清算書の発行日）")
    ap.add_argument("--due", help="お支払期限 YYYY/MM/DD（既定：清算書の支払期日）")
    ap.add_argument("--deliv", default="", help="納品日 YYYY/MM/DD（既定：空欄）")
    ap.add_argument("--reg", default="", help="委員会の登録番号")
    ap.add_argument("--bank", default="")
    ap.add_argument("--branch", default="")
    ap.add_argument("--acct-type", default="普通")
    ap.add_argument("--acct-no", default="")
    ap.add_argument("--acct-name", default="")
    ap.add_argument("--person", default="", help="先方ご担当者")
    ap.add_argument("--check-only", action="store_true", help="照合だけして請求書は作らない")
    ap.add_argument("--force", action="store_true", help="照合で不一致があっても作る")
    ap.add_argument("--static-print-rows", type=int, help="検証用：印刷範囲を固定（LibreOfficeでPDF確認するとき 52）")
    a = ap.parse_args()

    wb = load_workbook(a.settlement, data_only=True)
    for need in ("集計", "設定", "清算書⑦まとめ", "POSデータ蓄積"):
        if need not in wb.sheetnames:
            sys.exit(f"シート「{need}」がありません：{wb.sheetnames}")
    sm, st, s7, pos = wb["集計"], wb["設定"], wb["清算書⑦まとめ"], wb["POSデータ蓄積"]

    # ---- 計上月・日付 ----
    c = find_label(sm, "計上月")
    month = to_date(right_of(sm, c))
    if month is None:
        sys.exit("集計シートの計上月が読めません。清算書ブックをExcelで開いて保存し直してから実行してください（計算結果が保存されていない可能性）。")
    period = f"{month.year}年{month.month}月分"
    issue = to_date(right_of(sm, find_label(sm, "発行日")))
    due_c = find_label(sm, "支払期日（翌月末）")
    due = to_date(right_of(sm, due_c)) if due_c else None

    # ---- 設定 ----
    def setting(label):
        cell = find_label(st, label, col="B")
        return right_of(st, cell) if cell else None

    rate = setting("本グッズ販売手数料（参考：LTR→委員会）") or 0.2
    how = setting("端数処理：料率計算（③④⑤・販売手数料）") or "四捨五入"
    cust = setting("発行者") or "株式会社エルティーアール"
    addr = setting("住所") or ""
    me = setting("宛先") or "名探偵コナンダイナー共同事業推進委員会"

    # ---- 集計シートの区分別 税抜 ----
    hdr = find_label(sm, "区分", col="C")
    col_net = None
    for cc in sm[hdr.row]:
        if cc.value == "税抜（計）":
            col_net = cc.column
    base_sum = {}
    for r in range(hdr.row + 1, hdr.row + 20):
        lab = sm.cell(row=r, column=3).value
        if lab in [k for k, _, _ in CATEGORIES]:
            base_sum[lab] = sm.cell(row=r, column=col_net).value or 0

    # ---- POSデータから計算し直し ----
    rows = list(pos.iter_rows(values_only=True))
    head = list(rows[0])
    i_m, i_k, i_n = head.index("計上月"), head.index("区分"), head.index("税抜金額")
    base_pos = defaultdict(int)
    for r in rows[1:]:
        if r[i_m] is None:
            continue
        if to_date(r[i_m]) == month:
            base_pos[r[i_k]] += r[i_n] or 0

    # ---- 清算書⑦の参考欄 ----
    h7 = None
    for row in s7.iter_rows():
        for cc in row:
            if cc.value == "売上（税抜）":
                h7 = cc
    cols7 = {s7.cell(row=h7.row, column=j).value: j for j in range(1, s7.max_column + 1)}
    seven = {}
    for key, label7, _ in CATEGORIES:
        cell = find_label(s7, label7, col="C")
        if cell:
            seven[key] = (s7.cell(row=cell.row, column=cols7["売上（税抜）"]).value or 0,
                          s7.cell(row=cell.row, column=cols7["手数料（税抜）"]).value or 0)

    # ---- 照合 ----
    print(f"計上月：{period}　料率：{rate:.0%}　端数：{how}")
    print(f"{'区分':<12}{'⑦売上':>14}{'集計':>14}{'POS':>14}{'⑦20%':>12}{'再計算':>12}  判定")
    ok = True
    lines = []
    for key, _, name in CATEGORIES:
        b7, f7 = seven.get(key, (None, None))
        bs, bp = base_sum.get(key, 0), base_pos.get(key, 0)
        fee = round_by(bs * rate, how)
        good = (b7 == bs == bp) and (f7 == fee)
        ok &= good
        print(f"{key:<12}{b7 if b7 is not None else '-':>14,}{bs:>14,}{bp:>14,}"
              f"{f7 if f7 is not None else '-':>12,}{fee:>12,}  {'OK' if good else 'NG'}")
        if fee:
            lines.append((f"{name}　{period}\n売上（税抜）{bs:,}円 × {rate:.0%}", "10%", 1, None, fee))
    if not ok:
        print("※ 不一致があります。清算書の内容を確認してください。")
        if not a.force:
            sys.exit(2)
    if a.check_only:
        return

    for ex in a.extra:
        parts = ex.split("|")
        name = parts[0].replace("\\n", "\n")
        amt = int(str(parts[1]).replace(",", ""))
        tax = parts[2] if len(parts) > 2 else "10%"
        lines.append((name, tax, 1, None, amt))

    # ---- 宛先住所 "〒107-0061 東京都港区北青山2-9-16 AAビル" ----
    zip_, street, bldg = "", addr, ""
    t = addr.replace("〒", "").strip()
    if t[:8].replace("-", "").isdigit():
        zip_, street = t[:8], t[8:].strip()
    if " " in street:
        street, bldg = street.rsplit(" ", 1)

    # ---- 清算書No ----
    nos = []
    for sh in ("清算書⑦まとめ", "清算書①物販", "清算書②催事物販"):
        if sh in wb.sheetnames:
            cell = find_label(wb[sh], "清算書No")
            if cell and right_of(wb[sh], cell):
                nos.append(str(right_of(wb[sh], cell)))
    nos_txt = "／".join([nos[0]] + ["-" + n.split("-")[-1] for n in nos[1:]]) if nos else "清算書"
    rate_txt = f"{rate:.0%}"
    note = [DEFAULT_NOTE,
            f"・本グッズ販売手数料は清算書（{nos_txt}）の{period}売上（税抜）×{rate_txt}（1円未満{how}）です。"]
    note += [n if n.startswith("・") else "・" + n for n in a.note]

    fmt = lambda d: d.strftime("%Y/%m/%d") if d else ""
    subject = (a.subject or "「名探偵コナンダイナー」本グッズ販売手数料") + "　" + period
    data = {
        "date": a.date or fmt(issue), "no": a.no, "deliv": a.deliv, "due": a.due or fmt(due),
        "subject": subject,
        "cust": cust, "cust_zip": zip_, "cust_addr": street, "cust_bldg": bldg, "cust_person": a.person,
        "me": me, "me_reg": a.reg,
        "bank": a.bank, "branch": a.branch, "acct_type": a.acct_type, "acct_no": a.acct_no, "acct_name": a.acct_name,
        "note": "\n".join(note), "sales_name": "", "manual": lines, "products": [],
    }
    out = a.out or f"請求書_LTR_{month.year}年{month.month}月分.xlsx"
    build_workbook(out, data, static_print_rows=a.static_print_rows)

    # ---- 合計（税率ごとに1回・切り捨て） ----
    rates = {"10%": 0.10, "軽減8%": 0.08, "非課税": 0, "不課税": 0}
    sub = defaultdict(int)
    for _, tax, q, _, p in lines:
        sub[tax] += q * p
    tax_total = sum(round_by(v * rates[k], "切捨て") for k, v in sub.items())
    net = sum(sub.values())
    print("\n明細：")
    for i, (n, tax, q, _, p) in enumerate(lines, 1):
        print(f"  {i}. {n.splitlines()[0]}  {tax}  {q*p:,}")
    print(f"小計 {net:,} ／ 消費税 {tax_total:,} ／ 合計 {net + tax_total:,}")
    print("保存：", out)


if __name__ == "__main__":
    main()
