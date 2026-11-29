#!/usr/bin/env python3
"""名探偵コナンダイナー 仕入データ（支払依頼一覧 Sheet1）を、決定済みの按分ルールに合わせて修正する。
xlsx を展開して XML を直接編集（書式・データ検証を保つ）。
使い方: python3 -I fix_conan_purchase.py <展開済みフォルダ> <元xlsx>
修正する列: P フラグ / Q リース / V 費目 / W 備考（元の備考の後ろに【按分】の詳細を追記）/ X PL/BS / Y 分類 / Z 勘定科目 / AA 補助科目
AB（ユーザーのメモ）と それ以外の列は変更しない。決定内容は references/rules.md H章・I章・conan-diner.md。
"""
import re, sys, html, openpyxl, datetime as dt
DIR, SRC = sys.argv[1], sys.argv[2]

THREE = '3カ月按分（2026/11/16〜2027/2/28。11月は営業14日の日割り［11/18休業除く］、12月以降は各月の暦日数で残額を取り崩し）'
# 費目 → (大分類, 計上方法の説明, 開催場所)
RULE = {
    'デザイン費': ('共通', THREE, '両方（カフェ/POPUPの配分は確認中）'),
    'ノベルティ原価': ('共通', THREE, '両方（カフェ/POPUPの配分は確認中）'),
    '施工装飾費': ('共通', THREE, '両方'),
    'その他雑費': ('共通', '一括計上（計上月に全額）', '両方（カフェ/POPUPの配分は確認中）'),
    '版権使用料': ('共通', '前払RY（版権元製造RY）：MGと合算して、毎月の販売RY（飲食RY＝税抜希望小売×5%、予約RY＝予約価格×5%）の分だけ古い順に取り崩し', 'カフェ'),
    'MG': ('共通', '前払RY（版権元製造RY）：版権使用料と合算して、毎月の販売RY（飲食RY＝税抜希望小売×5%、予約RY＝予約価格×5%）の分だけ古い順に取り崩し', 'カフェ'),
    '飲食資材': ('飲食', THREE + '。飲食特典も飲食資材に含む', 'カフェ'),
    '飲食資材付随原価': ('飲食', THREE, 'カフェ'),
    '物流費': ('飲食', '一括計上（計上月に全額）', 'カフェ'),
    '予約特典原価': ('予約', '在庫計上（毎月、配布した数の分だけ計上）', 'カフェ（POPUPは予約なし）'),
    '消耗資材原価': ('その他', THREE + '（店舗資材）', 'カフェ'),
}
QTY = {}
for n in (25, 26, 27, 28, 33, 34, 45, 46, 48, 83, 85, 97, 101, 102, 103, 104, 105, 106):
    QTY[n] = 'プレミアム人数（検品後に確定）÷製造数5,000（MD計画【資材】発注一覧、7種計・予備含む）'
for n in (29, 30): QTY[n] = '予約者数÷製造数40,005（通常予約特典 カード付き招待状、予備含む）'
for n in (39, 40): QTY[n] = '謎解き配布数÷製造数15,000（謎解きクリア特典202612 ステッカー）'
QTY[84] = '予約者数÷製造数45,005（通常40,005＋プレミアム5,000。予約特典全般の生産管理費）'
# 原価の推定勘定（空欄補完用）: 費目 → (勘定科目, 補助科目)
ACC = {'予約特典原価': ('仕入高', '予約特典原価'), 'デザイン費': ('外注費', 'デザイン費'), '飲食資材': ('仕入高', '飲食資材'),
       '飲食資材付随原価': ('外注費', '飲食資材付随原価'), '消耗資材原価': ('仕入高', '消耗資材原価'), '物流費': ('運賃', '物流費'),
       'その他雑費': ('外注費', 'その他雑費')}
SGA_ACC = {'システム関連費': ('システム関連費', '保守費'), '消耗品費': ('消耗品費', '消耗品費'), '雑費': ('雑費', '印刷費'),
           '広告宣伝費': ('広告宣伝費', 'プロモーション')}
# 行ごとの決定（フラグ, 費目, 追記メモ）。None は元のまま
ROW = {
    1: ('原価', 'デザイン費', '費目空欄→デザイン費（KV描き下ろし画稿費）'),
    2: ('原価', 'ノベルティ原価', '費目空欄→ノベルティ原価、フラグ販管費→原価（2026-11-29 決定）。勘定科目は販売促進費のまま ※要確認'),
    3: ('原価', '版権使用料', '費目空欄→版権使用料、フラグ販管費→原価。場面写提供費は版権元製造RYとしてMGと合算'),
    4: ('原価', 'デザイン費', '費目空欄→デザイン費（制服デフォルメイラスト）、フラグ販管費→原価'),
    5: ('原価', 'デザイン費', 'フラグ販管費→原価'),
    6: ('販管費', '修繕費', '費目空欄→修繕費（勘定科目どおり）'),
    7: ('その他', 'その他', 'オーダーライン（総額19,500,000円）の前払い半額。残金は後日請求。固定資産台帳のリース資産010「オーダーライン」（リース期間定額法60か月、月325,000円）で償却するため按分は対象外。リース料の支払額ではなく台帳の償却額を正とする'),
    8: ('原価', 'ノベルティ原価', '費目空欄→ノベルティ原価、フラグ販管費→原価。勘定科目は販売促進費のまま ※要確認'),
    9: ('原価', 'デザイン費', '費目空欄→デザイン費（イラストトレース）、フラグ販管費→原価'),
    10: ('原価', 'デザイン費', '費目空欄→デザイン費（コナンパン試作型代）、フラグ販管費→原価'),
    11: ('原価', 'MG', '「リースかも？」→ MG（ロイヤリティの前払い）と決定。リースではない'),
    12: ('原価', 'デザイン費', 'フラグ販管費→原価'),
    13: ('削除(重複)', '雑費', '【削除・按分対象外】No.79＋No.80（6月LTR立替 描き下ろし 350,000＋88,000）と重複。11月処理のLTR費用でやり直し、社内削除済み'),
    14: ('販管費', '消耗品費', '費目 WEB費（LTR財務管理表に無い）→ 消耗品費（制服費用、勘定科目どおり）'),
    15: ('原価', 'その他雑費', 'フラグ販管費→原価'),
    16: ('原価', 'ノベルティ原価', '費目 ノベルティ製造原価（LTRに無い）→ ノベルティ原価、フラグ販管費→原価'),
    17: ('販管費', '消耗品費', '費目空欄→消耗品費（レジ関連費、勘定科目どおり）'),
    18: ('原価', '版権使用料', '費目空欄→版権使用料（場面写提供・店内音声収録）。版権元製造RYとしてMGと合算'),
    19: ('原価', 'デザイン費', 'フラグ販管費→原価 ※内容は電車ジャック（プロモーション）、勘定は広告宣伝費 → 販管費/広告宣伝費が適切か要確認'),
    20: ('削除(重複)', '雑費', '【削除・按分対象外】11月処理のLTR立替明細（No.76〜92）でやり直し、社内削除済み'),
    21: ('原価', 'その他雑費', 'フラグ販管費→原価 ※内容は制服費用、勘定は消耗品費 → No.14と同じ販管費/消耗品費が適切か要確認'),
    22: ('原価', 'デザイン費', 'フラグ販管費→原価'),
    23: (None, None, '按分対象外（釣銭準備金。アサヒセキュリティへ一括支払で管理）'),
    42: ('原価', '飲食資材付随原価', '費目 予約特典原価→飲食資材付随原価（テイクアウトボトル特殊試験費、2026-11-29 決定）'),
    78: ('原価', 'その他雑費', 'フラグ販管費→原価'),
    97: (None, None, '税抜額が小数（821,461.2）。税込903,607÷1.1＝821,461 → 税抜額の入力を確認してください ※要確認'),
}

ws = openpyxl.load_workbook(SRC, read_only=True, data_only=True)['Sheet1']
rows = {}
for i, r in enumerate(ws.iter_rows(min_row=4, values_only=True), 4):
    if isinstance(r[1], (int, float)) and (r[5] or r[6]): rows[int(r[1])] = (i, r)

def detail(no, flag, himoku, r):
    if flag == '削除(重複)': return None
    if no == 7: return '【按分】固定資産（リース資産010 オーダーライン）・台帳の減価償却で計上・按分対象外'
    if no == 23: return '【按分】対象外'
    if flag == '販管費':
        return f'【按分】販管費／{himoku}・按分しない（計上月 {r[3]} に全額）・開催場所 両方（カフェ/POPUPの配分は確認中）'
    big, method, place = RULE[himoku]
    s = f'【按分】{big}／{himoku}・{method}・開催場所 {place}'
    if no in QTY: s += f'・基準: {QTY[no]}'
    return s

def month(v):
    return (dt.date(1899, 12, 30) + dt.timedelta(days=int(v))).strftime('%Y年%-m月') if isinstance(v, (int, float)) else str(v)

changes = {}
for no, (i, r) in rows.items():
    flag0, himoku0 = r[15], r[21]
    flag, himoku, memo = ROW.get(no, (None, None, None))
    flag = flag or flag0; himoku = himoku if himoku is not None else himoku0
    rr = list(r); rr[3] = month(r[3])
    d = detail(no, flag, himoku, rr)
    w_old = (r[22] or '').strip()
    parts = [w_old] if w_old else []
    if memo: parts.append('【修正 2026-11-29】' + memo)
    if d: parts.append(d)
    cells = {'P': flag, 'V': himoku or '', 'W': '\n'.join(parts)}
    # 空欄の勘定（行24以降など）を費目から補完
    if r[23] in (None, '') and flag in ('原価', '販管費'):
        if flag == '原価': acc = ACC.get(himoku); x, y = 'PL', '売上原価'
        else: acc = SGA_ACC.get(himoku); x, y = 'PL', '販売費及び一般管理費'
        if acc:
            cells.update({'X': x, 'Y': y, 'Z': acc[0], 'AA': acc[1]})
            cells['W'] += '\n※PL/BS・分類・勘定科目・補助科目は費目から推定して入力（要確認）'
    elif flag == '原価' and r[24] == '販売費及び一般管理費':
        cells['Y'] = '売上原価'
        cells['W'] += '\n※フラグ原価に合わせて分類を売上原価に修正（勘定科目・補助科目は元のまま）'
    if no == 7:
        cells.update({'Q': '一部', 'X': 'BS', 'Y': '固定資産', 'Z': 'リース資産', 'AA': 'オーダーライン（前払・半額）'})
        cells['W'] += '\n※リース欄「リース全額」→「一部」（総額19,500,000円のうち前払い半額）。分類はBS／固定資産に修正（要確認）'
    changes[i] = cells

p = f'{DIR}/xl/worksheets/sheet1.xml'
s = open(p, encoding='utf-8').read()
def colnum(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n
def setcell(row_xml, r, col, val, style):
    if val == '':
        cell = f'<c r="{col}{r}" s="{style}"/>'
    else:
        cell = f'<c r="{col}{r}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{html.escape(str(val))}</t></is></c>'
    pat = re.compile(r'<c r="%s%d"[^>]*?(?:/>|>.*?</c>)' % (col, r), re.S)
    m = pat.search(row_xml)
    if m:
        sm = re.search(r's="(\d+)"', m.group(0))
        if sm: cell = re.sub(r's="\d+"', f's="{sm.group(1)}"', cell, count=1)
        return row_xml[:m.start()] + cell + row_xml[m.end():]
    for c in re.finditer(r'<c r="([A-Z]+)%d"[^>]*?(?:/>|>.*?</c>)' % r, row_xml, re.S):
        if colnum(c.group(1)) > colnum(col): return row_xml[:c.start()] + cell + row_xml[c.start():]
    k = row_xml.rindex('</row>'); return row_xml[:k] + cell + row_xml[k:]
STYLE = {'P': '30', 'Q': '30', 'V': '32', 'W': '33', 'X': '39', 'Y': '39', 'Z': '39', 'AA': '39'}
for r, cells in changes.items():
    m = re.search(r'<row r="%d"[^>]*>.*?</row>' % r, s, re.S)
    x = re.sub(r' spans="[^"]*"', '', m.group(0), count=1)
    x = re.sub(r' ht="[^"]*" customHeight="1"', '', x, count=1)   # 備考が増えるので行の高さ固定を外す
    for col, v in cells.items(): x = setcell(x, r, col, v, STYLE[col])
    s = s[:m.start()] + x + s[m.end():]
open(p, 'w', encoding='utf-8').write(s)
print('rows updated', len(changes))
