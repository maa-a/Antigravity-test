# -*- coding: utf-8 -*-
"""Teams のチャット画面をコピーしたテキストを、メッセージ単位の JSON に変換する。

使い方:
  python3 parse_teams_chat.py thread  <入力.txt> <出力.json>   # 日時つきのスレッド（「〜 が作成」行があるもの）
  python3 parse_teams_chat.py blocks  <入力.txt> <出力.json>   # 日時のない短い会話（空白1文字の行で区切られているもの）
  python3 parse_teams_chat.py lines   <入力.txt> <出力.json>   # 画面のその他の表示（1行ずつ）

どの形式でも、各要素に "raw"（その要素に含まれる元の行をそのまま連結したもの）を必ず持たせる。
全要素の raw を順に連結すると、入力ファイルの全行が1行も欠けずに復元できる（check_roundtrip で検証）。
"""
import json
import re
import sys

DATE_SEP = re.compile(r'^(\d{1,2}月\d{1,2}日|[月火水木金土日]曜日|昨日|今日)$')
TIME = re.compile(r'^(\d{2}/\d{2}|[月火水木金土日]曜日|昨日|今日) \d{1,2}:\d{2}$')
PREVIEW = re.compile(r'^(.*)、(\S+ \S+) が作成(、添付ファイルあり。)?$')
QUOTE_DT = re.compile(r'^\d{4}/\d{2}/\d{2} \d{1,2}:\d{2}$')
PERSON = re.compile(r'^\S+ \S+$')
REACTION = re.compile(r'^(\d+ 件の .+ リアクション。|リアクション .+|\d+)$')
ATTACH = re.compile(r'(\.(pdf|PDF|xlsx|xlsm|xls|pptx|docx|csv|png|jpg)$|^📄( 📄)*$|^📷( 📷)*$|^personal > )')
SYSTEM = re.compile(r'(をチャットに追加|グループ名を|ユーザーが追加されました)')
PINNED = re.compile(r'^(\S+ \S+): .+\.\.\.$')


def parse_thread(lines):
    items, cur, date_label = [], None, ''

    def close():
        nonlocal cur
        if cur:
            items.append(finish(cur))
            cur = None

    for ln in lines:
        s = ln.strip()
        if DATE_SEP.match(s):
            close()
            date_label = s
            items.append({'type': 'date', 'label': s, 'raw': ln})
            continue
        if SYSTEM.search(s) and cur is None or (SYSTEM.search(s) and not cur.get('_body_started')):
            close()
            items.append({'type': 'system', 'text': s, 'raw': ln})
            continue
        if PINNED.match(s):
            close()
            items.append({'type': 'pinned', 'text': s, 'raw': ln})
            continue
        m = PREVIEW.match(s)
        if m:
            close()
            cur = {'type': 'message', 'date_label': date_label, 'preview': s, 'author': m.group(2),
                   'has_attachment_flag': bool(m.group(3)), '_lines': [ln]}
            continue
        if cur is None:
            # 見出し行（「〜 が作成」）より前から始まるメッセージ（コピーの先頭が途中から始まった場合）
            cur = {'type': 'message', 'date_label': date_label, 'preview': '', 'author': '',
                   'fragment': True, 'has_attachment_flag': False, '_lines': ['', ln]}
            continue
        cur['_lines'].append(ln)
    close()
    return items


def finish(m):
    lines = m.pop('_lines')
    m['raw'] = '\n'.join(lines[1:] if m.get('fragment') else lines)
    body_lines = lines[1:]
    time, edited, quotes, attach, react, body = '', False, [], [], [], []
    i = 0
    # ヘッダー（名前・日時・編集済み）
    head_seen = 0
    author_seen = False
    while i < len(body_lines) and head_seen < 3:
        s = body_lines[i].strip()
        if TIME.match(s) and not time:
            time = s
        elif s == '編集済み':
            edited = True
        elif s == m['author'] and not author_seen:
            author_seen = True
        else:
            break
        i += 1
        head_seen += 1
    rest = body_lines[i:]
    j = 0
    while j < len(rest):
        s = rest[j].strip()
        nxt = rest[j + 1].strip() if j + 1 < len(rest) else ''
        if PERSON.match(s) and QUOTE_DT.match(nxt):
            k = j + 2
            while k < len(rest) and not rest[k].strip():
                k += 1
            qtext = rest[k].strip() if k < len(rest) else ''
            quotes.append({'author': s, 'datetime': nxt, 'text': qtext})
            j = k + 1
            continue
        if REACTION.match(s) and (j >= len(rest) - 3 or s.startswith('リアクション')):
            react.append(s)
        elif ATTACH.search(s):
            attach.append(s)
            body.append(rest[j])
        else:
            body.append(rest[j])
        j += 1
    while body and not body[-1].strip():
        body.pop()
    while body and not body[0].strip():
        body.pop(0)
    m.update({'time': time, 'edited': edited, 'quotes': quotes, 'attachments': attach,
              'reactions': react, 'body': '\n'.join(body)})
    return m


def parse_blocks(lines):
    items, buf = [], []
    for ln in lines + [' ']:
        if ln != '' and ln.strip() == '':
            if buf:
                items.append({'type': 'block', 'raw': '\n'.join(buf + [ln]) if ln is not lines[-1] else '\n'.join(buf)})
                buf = []
            else:
                items.append({'type': 'separator', 'raw': ln})
            continue
        buf.append(ln)
    # 末尾に足した番兵の分を除く
    if items and items[-1].get('type') == 'separator' and items[-1]['raw'] == ' ' and (not lines or lines[-1] != ' '):
        items.pop()
    return items


def parse_lines(lines):
    return [{'type': 'line', 'text': ln.strip(), 'raw': ln} for ln in lines]


def check_roundtrip(lines, items):
    joined = '\n'.join(it['raw'] for it in items)
    return joined.split('\n') == lines or joined.split('\n')[:len(lines)] == lines


def main():
    mode, src, dst = sys.argv[1:4]
    text = open(src, encoding='utf-8').read()
    lines = text.split('\n')
    if lines and lines[-1] == '':
        lines = lines[:-1]
    items = {'thread': parse_thread, 'blocks': parse_blocks, 'lines': parse_lines}[mode](lines)
    ok = check_roundtrip(lines, items)
    json.dump({'source': src, 'mode': mode, 'line_count': len(lines), 'roundtrip_ok': ok, 'items': items},
              open(dst, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    kinds = {}
    for it in items:
        kinds[it['type']] = kinds.get(it['type'], 0) + 1
    print(f'{src}: {len(lines)} lines -> {len(items)} items {kinds}  roundtrip_ok={ok}')


if __name__ == '__main__':
    main()
