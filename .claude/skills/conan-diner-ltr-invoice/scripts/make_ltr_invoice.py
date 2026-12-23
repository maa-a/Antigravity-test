"""LTRの清算書ブックから「委員会 → 株式会社エルティーアール」宛の月次請求書を作る。

1. 清算書⑦まとめの「本グッズ販売手数料（20%）」を、清算書の集計・POSデータから計算し直して照合する
2. 一致すれば、請求書フォーマット（invoice_format.py）に明細を入れて xlsx を保存する
3. 小計・消費税（10%・1回切り捨て）・合計を表示する

例：
  python make_ltr_invoice.py 清算書.xlsx \
      --extra "プレオープン貸切料（終日貸し切り）最低保証額\\n2026年11月24日／最大受け入れ数102名|646000" \
      --subject "「名探偵コナンダイナー」本グッズ販売手数料・プレオープン貸切料" \
      --deposit "BEENOS|BEENOS（AniBox）|433400"

--deposit を付けると、同じブックに「預り金処理用」の請求書セット（基本情報（BEENOS）／請求書（BEENOS）／
請求書（控）（BEENOS）／受領書（BEENOS）など）を追加する。宛先・自社名・登録番号・振込先・日付は本体の請求書と同じ。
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


def month_end(d):
    """d の月の末日"""
    nxt = dt.date(d.year + (d.month == 12), d.month % 12 + 1, 1)
    return nxt - dt.timedelta(days=1)


def next_month_end(d):
    """d の翌月の末日（月末締め・翌月末払いの支払期限）。土日なら直前の金曜日（祝日は考慮しない）"""
    e = month_end(month_end(d) + dt.timedelta(days=1))
    while e.weekday() >= 5:
        e -= dt.timedelta(days=1)
    return e


def parse_ymd(s):
    return dt.date(*map(int, s.replace("-", "/").split("/")))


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
    ap.add_argument("--no", default=None, help="請求書番号（既定：請求日のYYYYMMDD-1。同じ宛先・同じ請求日で2枚目以降は-2,-3…）")
    ap.add_argument("--date", help="請求日 YYYY/MM/DD（既定：計上月の月末日）")
    ap.add_argument("--due", help="お支払期限 YYYY/MM/DD（既定：請求日の翌月末＝月末締め翌月末払い）")
    ap.add_argument("--deliv", default=None, help="納品日 YYYY/MM/DD（既定：請求日と同じ）")
    ap.add_argument("--reg", default="", help="登録番号（T＋13桁）")
    ap.add_argument("--reg-name", default="", help="登録番号の名義（例：株式会社エルティーアール）。請求書では「登録番号：名義」の下に番号")
    ap.add_argument("--me", default="", help="発行者名（既定：清算書の設定シートの宛先）")
    ap.add_argument("--set-json", action="append", default=[],
                    help="別宛の請求書セットを追加するJSON（例：東急レク宛）。キーは SKILL.md 参照")
    ap.add_argument("--bank", default="")
    ap.add_argument("--branch", default="")
    ap.add_argument("--acct-type", default="普通")
    ap.add_argument("--acct-no", default="")
    ap.add_argument("--acct-name", default="")
    ap.add_argument("--person", default="", help="先方ご担当者")
    ap.add_argument("--deposit", action="append", default=[],
                    help="預り金処理用の請求書をシートで追加：'シート名ラベル|相手・内容|金額[|税区分（既定 10%）]'（複数可）")
    ap.add_argument("--deposit-note", action="append", default=[], help="預り金請求書の備考に追加する行")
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
    me = a.me or setting("宛先") or "名探偵コナンダイナー共同事業推進委員会"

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
        "date": a.date or fmt(month_end(month)), "no": a.no, "deliv": a.deliv,
        "due": a.due or fmt(next_month_end(parse_ymd(a.date) if a.date else month)),
        "subject": subject,
        "cust": cust, "cust_zip": zip_, "cust_addr": street, "cust_bldg": bldg, "cust_person": a.person,
        "me": me, "me_reg": a.reg, "me_reg_name": a.reg_name,
        "bank": a.bank, "branch": a.branch, "acct_type": a.acct_type, "acct_no": a.acct_no, "acct_name": a.acct_name,
        "note": "\n".join(note), "sales_name": "", "manual": lines, "products": [],
    }
    # ---- 預り金処理用の追加請求書（例：BEENOS（AniBox）の売上） ----
    extra_sets = []
    yoyaku = None
    for r in range(hdr.row + 1, hdr.row + 20):
        if sm.cell(row=r, column=3).value == "予約":
            yoyaku = [sm.cell(row=r, column=j).value or 0 for j in (col_net, col_net + 1, col_net + 2)]
    for dep in a.deposit:
        parts = dep.split("|")
        if len(parts) < 3:
            sys.exit(f"--deposit の形式が違います：{dep}（'ラベル|相手・内容|金額[|税区分]'）")
        label, what, amt = parts[0], parts[1], int(parts[2].replace(",", ""))
        tax = parts[3] if len(parts) > 3 else "10%"
        if yoyaku:
            print(f"参考：清算書 集計「予約」税抜 {yoyaku[0]:,}／消費税 {yoyaku[1]:,}／税込 {yoyaku[2]:,}"
                  f"　→ 指定額 {amt:,} は{'税抜と一致' if amt == yoyaku[0] else '税込と一致' if amt == yoyaku[2] else '一致なし（要確認）'}")
        dnote = [DEFAULT_NOTE,
                 f"・{what}の{period}売上を、貴社にて預り金としてご処理いただくためのご請求です。"]
        dnote += [n if n.startswith("・") else "・" + n for n in a.deposit_note]
        d2 = dict(data)
        d2.update({"subject": f"「名探偵コナンダイナー」{what}売上（預り金）　{period}",
                   "note": "\n".join(dnote),
                   "manual": [(f"{what}　{period}売上\n貴社預り金としてのご処理分", tax, 1, None, amt)]})
        extra_sets.append((label, d2))

    # ---- 別宛の請求書（JSON）：例 東急レク宛 ----
    import json
    for path in a.set_json:
        with open(path, encoding="utf-8") as fh:
            j = json.load(fh)
        d3 = dict(data)
        # 日付の既定：JSONの "month"（例 "2026-12"）の月末が請求日、翌月末が支払期限（20日締めのBEENOSも同じ）
        if "month" in j:
            m = dt.date(*map(int, j["month"].split("-")[:2]), 1)
            d3["date"] = fmt(month_end(m))
            d3["due"] = fmt(next_month_end(m))
            d3["no"] = None
            d3["deliv"] = None
        for k in ("date", "no", "deliv", "due", "cust", "cust_zip", "cust_addr", "cust_bldg", "cust_person",
                  "bank", "branch", "acct_type", "acct_no", "acct_name"):
            if k in j:
                d3[k] = j[k]
        import re
        subj = j.get("subject", "")
        # 件名に「YYYY年M月」が入っていなければ清算書の計上月を付ける
        d3["subject"] = subj + ("　" + period if subj and not re.search(r"\d{4}年\d{1,2}月", subj) else "")
        d3["note"] = "\n".join([DEFAULT_NOTE] + [n if n.startswith("・") else "・" + n for n in j.get("note", [])])
        d3["manual"] = [(it[0], it[2] if len(it) > 2 else "10%", 1, None, int(it[1])) for it in j["items"]]
        extra_sets.append((j["label"], d3))

    # ---- 請求書番号・納品日の既定 ----
    # 番号＝請求日のYYYYMMDD-1。同じ宛先・同じ請求日の2枚目以降は -2, -3 …。納品日の既定は請求日と同じ
    seq = defaultdict(int)
    for d in [data] + [d for _, d in extra_sets]:
        if d.get("deliv") is None:
            d["deliv"] = d["date"]
        if d.get("no") is None:
            if d["date"]:
                key = (d["cust"], d["date"])
                seq[key] += 1
                d["no"] = d["date"].replace("/", "") + f"-{seq[key]}"
            else:
                d["no"] = ""

    out = a.out or f"請求書_LTR_{month.year}年{month.month}月分.xlsx"
    build_workbook(out, data, static_print_rows=a.static_print_rows, extra_sets=extra_sets)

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
    for label, d2 in extra_sets:
        s2 = defaultdict(int)
        for n, tax, q, _, p in d2["manual"]:
            s2[tax] += q * p
            print(f"[{label}] {n.splitlines()[0]}  {tax}  {q*p:,}")
        t2 = sum(round_by(v * rates[k], "切捨て") for k, v in s2.items())
        print(f"[{label}] 小計 {sum(s2.values()):,} ／ 消費税 {t2:,} ／ 合計 {sum(s2.values()) + t2:,}")
    print("保存：", out)


if __name__ == "__main__":
    main()
