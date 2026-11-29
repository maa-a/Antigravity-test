#!/usr/bin/env python3
"""経費按分ブック（新案件テンプレート）の Power Query ロジック（PQ_Alloc_Draft / PQ_CloseTarget / PQ_PostingByUnitID）を
Python で再現し、ブック内の 05/06/07 シートのキャッシュ値と突き合わせる検証ツール。

使い方:
  python3 -I simulate_alloc.py <xlsx> [--month YYYY-MM] [--pre-close]
    --month     対象月（省略時は 01_設定!B1 = 名前付き範囲 TargetMonth）
    --pre-close 確定台帳(T_Fixed)から「対象月の行」を除外して計算（締め前の状態を再現）

ロジックは references/pq-logic.md と完全一致させること。ロジックを変更したら
このスクリプトも同時に更新する。
"""
import sys, math, argparse, datetime, collections
import openpyxl

def ms(d):  # 月初に正規化
    if isinstance(d, datetime.datetime): d = d.date()
    if isinstance(d, datetime.date): return d.replace(day=1)
    try: return datetime.date.fromisoformat(str(d)[:10]).replace(day=1)
    except Exception: return None

def dt(d):
    if d is None or '0000' in str(d): return None
    if isinstance(d, datetime.datetime): return d.date()
    if isinstance(d, datetime.date): return d
    try: return datetime.date.fromisoformat(str(d)[:10])
    except Exception: return None

def num(v):
    try: return float(v) if v not in (None, '') else 0
    except Exception: return 0

def rows(ws, hdr_row, c1, c2):
    hdr = [c.value for c in ws[hdr_row][c1-1:c2]]
    for r in range(hdr_row+1, ws.max_row+1):
        vals = [c.value for c in ws[r][c1-1:c2]]
        yield dict(zip(hdr, vals))

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsx'); ap.add_argument('--month'); ap.add_argument('--pre-close', action='store_true')
    a = ap.parse_args()
    wb = openpyxl.load_workbook(a.xlsx, data_only=True)
    tm = ms(a.month + '-01') if a.month else ms(wb['01_設定']['B1'].value)

    # PQ_EventBase
    ev = []
    for r in rows(wb['03_開催_T_Event'], 1, 1, 9):
        if r['案件ID(IP管理ID)'] in (None, '') or str(r['案件ID(IP管理ID)']).strip() == '': continue
        ev.append(dict(case=str(r['案件ID(IP管理ID)']), eid='' if r['開催ID'] is None else str(r['開催ID']),
                       code=str(r['案件コード'] or ''), m=ms(r['計上月(YYYY-MM)']), s=dt(r['開始日']), e=dt(r['終了日']),
                       days=int(num(r['開催日数'])), note=r['備考']))
    # PQ_Fixed / FixedSum
    fixed = [r for r in rows(wb['04_確定台帳_T_Fixed'], 1, 1, 18) if r['案件ID']]
    if a.pre_close: fixed = [r for r in fixed if ms(r['計上月']) != tm]
    fixed_ids = {str(r['開催ID']) for r in fixed}
    fsum = collections.defaultdict(float)
    for r in fixed: fsum[(str(r['案件ID']), str(r['品目コード']))] += num(r['計上額（確定）'])
    # PQ_FundCumByMonth（T_Fund のみ。T_Fund_NoAlloc は品目コード列が無いので全行除外される）
    fund = collections.defaultdict(float)
    for r in rows(wb['02_原資_T_Fund'], 2, 1, 12):
        code = r['品目コード']
        if code is None or str(code).strip() == '' or str(code).upper() == 'ナシ': continue
        m = ms(r['計上月(YYYY-MM)'])
        if m is None or m > tm: continue
        fund[(str(r['案件ID(IP管理ID)']), str(code))] += num(r['金額(税抜)'])
    # PQ_TotalDaysByMonth（全期間）
    total = collections.defaultdict(int)
    for e in ev: total[e['case']] += e['days']
    # 残日数
    remain = collections.defaultdict(int)
    for e in ev:
        if e['m'] and e['m'] >= tm and e['eid'] and e['eid'] not in fixed_ids and e['days'] > 0:
            remain[e['case']] += e['days']
    targets = [e for e in ev if e['m'] == tm and e['eid'] not in fixed_ids and e['days'] > 0]
    out = []
    for (case, code), cum in sorted(fund.items()):
        if cum <= 0: continue
        evs = sorted([e for e in targets if e['case'] == case], key=lambda e: (e['s'] or datetime.date.min, e['eid']))
        rem0 = cum - fsum[(case, code)]; accA = accD = 0
        for e in evs:
            remAmt = rem0 - accA
            remDays = max(remain[case] - accD, 0)
            d = e['days']
            price = 0 if remDays <= 0 else math.ceil(remAmt / remDays)
            amt = remAmt if remDays <= d else min(math.ceil(price * d), remAmt)
            out.append(dict(case=case, eid=e['eid'], code=code, m=tm, s=e['s'], e=e['e'], days=d, cum=cum,
                            fixed=fsum[(case, code)], rem=remAmt, total=total[case], remdays=remDays,
                            price=price, amt=amt, rem_end=remAmt-amt, remdays_end=max(remDays-d, 0), note=e['note']))
            accA += amt; accD += d
    print(f'対象月={tm}  確定台帳行数={len(fixed)}  pre_close={a.pre_close}')
    print('開催ID\t品目\t原資累計\t確定済\t残額(開始)\t総日数\t残日数\t開催日数\t単価\t計上額\t残額(終了)')
    for o in out:
        print(f"{o['eid']}\t{o['code'].split('FN-')[-1]}\t{o['cum']:.0f}\t{o['fixed']:.0f}\t{o['rem']:.0f}\t{o['total']}\t{o['remdays']}\t{o['days']}\t{o['price']:.0f}\t{o['amt']:.0f}\t{o['rem_end']:.0f}")
    # 05 シートキャッシュとの突合
    cache = {(str(r['開催ID']), r['品目コード']): r for r in rows(wb['05_按分案_PQ_Alloc_Draft'], 4, 1, 17) if r['開催ID']}
    if cache:
        ng = 0
        for o in out:
            c = cache.get((o['eid'], o['code']))
            if not c or num(c['計上額（案）']) != o['amt'] or num(c['単価（案）']) != o['price']:
                ng += 1; print('  不一致:', o['eid'], o['code'], o['amt'], c and c['計上額（案）'])
        print(f'05シートキャッシュ突合: {len(out)}行中 不一致{ng}行 (キャッシュ{len(cache)}行)')
    # PQ_PostingByUnitID 相当
    mp = {str(r['開催ID']): (r['計上単位ID(店舗別数字ID)'], r['店舗名']) for r in rows(wb['09_開催→店舗マップ_T_EventPostMap'], 1, 1, 4) if r['開催ID']}
    g = collections.OrderedDict()
    for o in out:
        k = (mp.get(o['eid'], (None, None))[0], mp.get(o['eid'], (None, None))[1], o['code'])
        x = g.setdefault(k, dict(amt=0, rem=collections.defaultdict(lambda: None), ids=[]))
        x['amt'] += o['amt']
        x['rem'][o['case']] = o['rem_end'] if x['rem'][o['case']] is None else min(x['rem'][o['case']], o['rem_end'])
        if o['eid'] not in x['ids']: x['ids'].append(o['eid'])
    print('\n[店舗別集計] 計上単位ID\t店舗名\t品目\t計上額合計\t残額\t開催ID一覧')
    for k, x in sorted(g.items(), key=lambda kv: (str(kv[0][0]), kv[0][2])):
        print(f"{k[0]}\t{k[1]}\t{k[2].split('FN-')[-1]}\t{x['amt']:.0f}\t{sum(x['rem'].values()):.0f}\t{', '.join(x['ids'])}")

if __name__ == '__main__':
    main()
