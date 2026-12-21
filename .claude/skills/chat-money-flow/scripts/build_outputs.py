# -*- coding: utf-8 -*-
"""会話ログ（parse_teams_chat.py の出力）と整理内容（analysis.json）から、Excel と Markdown を作る。

使い方:
  python3 build_outputs.py <config.json>

config.json の例:
{
  "analysis": "analysis.json",
  "threads": [{"title": "LTRコナンダイナー締め", "json": "p3.json", "date_alias": {"月曜日": "12/14（推定）"}}],
  "blocks": [{"title": "グループチャット（12月中旬）", "raw": "raw_part1_group.txt", "segments": "segments.json"}],
  "screen": {"title": "Teams画面の付随表示", "json": "p2.json", "related_keywords": ["コナン", "LTR"]},
  "raw_files": [["グループチャット", "raw_part1_group.txt"], ["締めチャット", "raw_part3_shime.txt"]],
  "out_xlsx": "out.xlsx", "out_md": "out.md"
}
segments.json は、日時の出ない会話をメッセージに区切るための指定（1始まりの行番号）:
[{"from": 1, "to": 7, "sender": "山崎 詩織", "sender_basis": "推定：…", "to_whom": "遠藤 真理", "quote_lines": [1, 2]}]
"""
import json
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

FN = '游ゴシック'
NAVY = '2D4A78'
HEAD = PatternFill('solid', fgColor='E7EDF6')
SEC = PatternFill('solid', fgColor='DCE4F0')
thin = Side(style='thin', color='9AA5B5')
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(vertical='top', wrap_text=True)
STATUS_FILL = {'整合': 'E3F3EA', '整合（要確認あり）': 'FFF4C2', '一部要確認': 'FFF4C2', '要確認': 'FBE3E1',
               '契約に定めなし': 'FBE3E1', '契約に定めなし（要確認）': 'FBE3E1'}


def F(size=10, bold=False, color='151C27'):
    return Font(name=FN, size=size, bold=bold, color=color)


def sheet(wb, title, headers, widths, rows, note=None, status_col=None):
    ws = wb.create_sheet(title)
    ws.sheet_view.showGridLines = False
    r0 = 1
    if note:
        ws.cell(1, 1, note).font = F(9, color='4C5768')
        ws.cell(1, 1).alignment = Alignment(wrap_text=True, vertical='top')
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        ws.row_dimensions[1].height = 30
        r0 = 2
    for j, (h, w) in enumerate(zip(headers, widths)):
        c = ws.cell(r0, j + 1, h)
        c.font, c.fill, c.border = F(9, True), HEAD, BOX
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[openpyxl.utils.get_column_letter(j + 1)].width = w
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = ws.cell(r0 + 1 + i, j + 1, v)
            c.font, c.border, c.alignment = F(9), BOX, WRAP
        if status_col is not None:
            st = row[status_col]
            if st in STATUS_FILL:
                ws.cell(r0 + 1 + i, status_col + 1).fill = PatternFill('solid', fgColor=STATUS_FILL[st])
    ws.freeze_panes = ws.cell(r0 + 1, 1)
    ws.auto_filter.ref = f'A{r0}:{openpyxl.utils.get_column_letter(len(headers))}{r0 + len(rows)}'
    ps = ws.page_setup
    ps.orientation, ps.paperSize, ps.fitToWidth, ps.fitToHeight = 'landscape', ws.PAPERSIZE_A4, 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f'{r0}:{r0}'
    return ws


def thread_rows(cfg):
    d = json.load(open(cfg['json'], encoding='utf-8'))
    alias = cfg.get('date_alias', {})
    rows, n = [], 0
    for it in d['items']:
        t = it['type']
        if t == 'message':
            n += 1
            tm = it.get('time') or ''
            day, hm = (tm.split(' ') + [''])[:2] if tm else (it.get('date_label', ''), '')
            day = alias.get(day, day)
            quotes = '\n'.join(f"［引用］{q['author']}（{q['datetime']}）\n{q['text']}" for q in it['quotes'])
            author = it['author'] or cfg.get('fragment_author', '（先頭が切れたメッセージ）')
            rows.append([n, day, hm, author, 'メッセージ', quotes, it['body'], '\n'.join(it['attachments']),
                         '\n'.join(it['reactions']), '編集済み' if it['edited'] else '', it['preview'], it['raw']])
        else:
            label = {'date': '日付の区切り', 'system': 'システム表示', 'pinned': 'ピン留め・通知表示', 'other': 'その他'}[t]
            text = it.get('label') or it.get('text', '')
            rows.append(['', alias.get(text, text) if t == 'date' else '', '', '', label, '', text, '', '', '', '', it['raw']])
    return rows


def block_rows(cfg):
    lines = open(cfg['raw'], encoding='utf-8').read().split('\n')
    segs = json.load(open(cfg['segments'], encoding='utf-8'))
    rows = []
    for k, s in enumerate(segs, 1):
        seg = lines[s['from'] - 1:s['to']]
        ql = s.get('quote_lines') or []
        qtext = '\n'.join(lines[i - 1] for i in ql)
        body = [ln for idx, ln in enumerate(seg, s['from']) if idx not in ql]
        while body and not body[-1].strip():
            body.pop()
        rows.append([k, s.get('date', ''), s['sender'], s.get('sender_basis', ''), s.get('to_whom', ''),
                     ('［引用］' + qtext) if qtext else '', '\n'.join(body), '\n'.join(seg)])
    covered = sorted(i for s in segs for i in range(s['from'], s['to'] + 1))
    assert covered == list(range(1, len(covered) + 1)) and len(covered) >= len([l for l in lines if l is not None]) - 1, \
        'segments が全行を覆っていない'
    return rows


def screen_rows(cfg):
    d = json.load(open(cfg['json'], encoding='utf-8'))
    kw = cfg.get('related_keywords', [])
    rows = []
    for i, it in enumerate(d['items'], 1):
        rel = '本件関連' if any(k in it['text'] for k in kw) else ''
        rows.append([i, rel, it['raw']])
    return rows


def md_table(headers, rows):
    esc = lambda v: str(v if v is not None else '').replace('|', '｜').replace('\n', '<br>')
    out = ['| ' + ' | '.join(headers) + ' |', '|' + '---|' * len(headers)]
    out += ['| ' + ' | '.join(esc(v) for v in r) + ' |' for r in rows]
    return '\n'.join(out)


def main():
    cfg = json.load(open(sys.argv[1], encoding='utf-8'))
    a = json.load(open(cfg['analysis'], encoding='utf-8'))
    wb = openpyxl.Workbook()
    cover = wb.active
    cover.title = '表紙'
    cover.sheet_view.showGridLines = False
    cover.column_dimensions['A'].width = 3
    cover.column_dimensions['B'].width = 26
    cover.column_dimensions['C'].width = 110
    cps = cover.page_setup
    cps.orientation, cps.paperSize, cps.fitToWidth, cps.fitToHeight = 'landscape', cover.PAPERSIZE_A4, 1, 0
    cover.sheet_properties.pageSetUpPr.fitToPage = True
    cover['B2'] = a['title']
    cover['B2'].font = F(15, True, NAVY)
    cover['B3'] = f"作成日：{a['as_of']}"
    cover['B3'].font = F(9, color='4C5768')
    r = 5
    cover.cell(r, 2, '対象').font = F(10, True)
    cover.cell(r, 3, a['scope']).alignment = WRAP
    cover.row_dimensions[r].height = 45
    r += 2
    cover.cell(r, 2, '読み方').font = F(10, True)
    for n in a['notes']:
        cover.cell(r, 3, '・' + n).alignment = WRAP
        r += 1
    r += 1
    cover.cell(r, 2, 'シート').font = F(10, True)
    sheet_list = [('変更点まとめ', '会計処理・金員の流れ・社内処理で、これまでと変わった点（時系列）'),
                  ('金員フロー', 'お金ごとに、払う側・受け取る側・請求書の発行者・時期・委員会側とLTR側の処理'),
                  ('業務分担_委員会とLTR', '業務ごとに委員会側・LTR側が何をするか、社内の動き'),
                  ('委員会のみ・LTRのみ', 'どちらか一方だけが行う業務'),
                  ('社内の動き', '処理ごとの担当のつながり'),
                  ('契約照合', '現在の運用と契約書の条文の照合（整合／要確認／契約に定めなし）'),
                  ('要確認事項', '未決・要確認の事項と確認先'),
                  ('登場人物', '会話に出てくる人と役割（会話から分かる範囲）')]
    sheet_list += [(t['title'][:31], '会話ログ（一言一句そのまま）') for t in cfg.get('threads', [])]
    sheet_list += [(b['title'][:31], '会話ログ（日時の表示がない会話。発言者は推定）') for b in cfg.get('blocks', [])]
    if cfg.get('screen'):
        sheet_list.append((cfg['screen']['title'][:31], 'Teams画面のその他の表示（チャット一覧など）をそのまま'))
    for t, d in sheet_list:
        r += 1
        cover.cell(r, 2, t).font = F(10)
        cover.cell(r, 3, d).font = F(9, color='4C5768')

    chg_h = ['No', '時期', '区分', 'テーマ', 'これまで', '変更後（現在の取扱い）', '根拠（チャットの日時）']
    chg = [[i] + row for i, row in enumerate(a['changes'], 1)]
    sheet(wb, '変更点まとめ', chg_h, [5, 12, 11, 22, 40, 60, 22], chg)
    mf_h = ['No', 'お金の種類', '払う側', '受け取る側', '請求書・書面の発行者', '締め・時期', '委員会側の処理', 'LTR側の処理', '契約・ルールの根拠', '状況']
    mf = [[i] + row for i, row in enumerate(a['money_flows'], 1)]
    sheet(wb, '金員フロー', mf_h, [5, 24, 12, 16, 26, 18, 26, 26, 30, 24], mf)
    ro_h = ['業務', '委員会側', 'LTR側', '社内の動き・補足']
    sheet(wb, '業務分担_委員会とLTR', ro_h, [22, 50, 50, 34], a['roles'])
    co = [['委員会のみ'] + row for row in a['committee_only']] + [['LTRのみ'] + row for row in a['ltr_only']]
    sheet(wb, '委員会のみ・LTRのみ', ['区分', '業務', '担当', '内容'], [12, 34, 26, 70], co)
    sheet(wb, '社内の動き', ['処理', '担当のつながり'], [24, 120], a['internal_moves'])
    cc_h = ['論点', '現在の運用', '契約書の条文', '判定', 'コメント']
    sheet(wb, '契約照合', cc_h, [22, 34, 60, 14, 50], a['contract_check'], status_col=3)
    oi = [[i] + row for i, row in enumerate(a['open_items'], 1)]
    sheet(wb, '要確認事項', ['No', '事項', '内容', '確認先'], [5, 34, 70, 22], oi)
    sheet(wb, '登場人物', ['氏名', '会話から分かる役割'], [20, 100], a['people'])

    md = [f"# {a['title']}", '', f"作成日：{a['as_of']}", '', f"**対象**：{a['scope']}", '', '**読み方**', '']
    md += ['- ' + n for n in a['notes']] + ['']
    md += ['## 1. 変更点まとめ（会計処理・金員の流れ・社内処理）', '', md_table(chg_h, chg), '']
    md += ['## 2. 金員フロー（お金ごと）', '', md_table(mf_h, mf), '']
    md += ['## 3. 業務分担（委員会／LTR）', '', md_table(ro_h, a['roles']), '']
    md += ['## 4. 委員会のみ・LTRのみの業務', '', md_table(['区分', '業務', '担当', '内容'], co), '']
    md += ['## 5. 社内の動き', '', md_table(['処理', '担当のつながり'], a['internal_moves']), '']
    md += ['## 6. 契約照合', '', md_table(cc_h, a['contract_check']), '']
    md += ['## 7. 要確認事項', '', md_table(['No', '事項', '内容', '確認先'], oi), '']
    md += ['## 8. 登場人物', '', md_table(['氏名', '会話から分かる役割'], a['people']), '']

    sec = 9
    for t in cfg.get('threads', []):
        rows = thread_rows(t)
        sheet(wb, t['title'][:31], ['No', '日付', '時刻', '発言者', '区分', '引用', '本文', '添付', 'リアクション', '編集',
                                    '画面の要約行（Teams表示）', '原文（コピーしたまま）'],
              [5, 9, 7, 12, 10, 40, 60, 26, 18, 8, 34, 60], rows,
              note='本文・引用・添付・リアクションは原文から機械的に分けたもの。原文列にコピーしたままの全文を残している。')
        md += [f"## {sec}. 会話ログ：{t['title']}", '']
        for r_ in rows:
            if r_[4] != 'メッセージ':
                md += [f"**― {r_[4]}：{r_[6]} ―**", '']
                continue
            md += [f"### No.{r_[0]}　{r_[1]} {r_[2]}　{r_[3]}{'（編集済み）' if r_[9] else ''}", '']
            if r_[5]:
                md += ['> ' + ln for ln in r_[5].split('\n')] + ['']
            md += ['```text', r_[6], '```', '']
            if r_[7]:
                md += ['添付：' + r_[7].replace('\n', '、'), '']
            if r_[8]:
                md += ['リアクション：' + r_[8].replace('\n', '、'), '']
        sec += 1
    for b in cfg.get('blocks', []):
        rows = block_rows(b)
        sheet(wb, b['title'][:31], ['No', '日付', '発言者', '発言者の根拠', '宛先', '引用', '本文', '原文（コピーしたまま）'],
              [5, 12, 14, 34, 22, 40, 60, 60], rows,
              note='この会話は画面に日時と発言者が表示されていないため、引用関係と宛先から発言者を推定している。')
        md += [f"## {sec}. 会話ログ：{b['title']}", '', '※画面に日時と発言者が表示されていないため、発言者は推定。', '']
        for r_ in rows:
            md += [f"### No.{r_[0]}　{r_[2]}（{r_[3]}）→ {r_[4]}", '']
            if r_[5]:
                md += ['> ' + ln for ln in r_[5].split('\n')] + ['']
            md += ['```text', r_[6], '```', '']
        sec += 1
    if cfg.get('screen'):
        s = cfg['screen']
        rows = screen_rows(s)
        sheet(wb, s['title'][:31], ['No', '区分', '原文'], [6, 10, 120], rows,
              note='チャット一覧・通知などの画面表示。会話ではないが、削除せずにそのまま残している。「本件関連」はキーワードで機械的に付けた目印。')
        md += [f"## {sec}. {s['title']}（原文）", '', '```text'] + [r_[2] for r_ in rows] + ['```', '']
        sec += 1
    md += [f'## 付録. 原文（コピーしたまま）', '']
    for title, path in cfg.get('raw_files', []):
        md += [f'### {title}', '', '```text', open(path, encoding='utf-8').read().rstrip('\n'), '```', '']
    wb.save(cfg['out_xlsx'])
    open(cfg['out_md'], 'w', encoding='utf-8').write('\n'.join(md) + '\n')
    print('saved', cfg['out_xlsx'], cfg['out_md'])


if __name__ == '__main__':
    main()
