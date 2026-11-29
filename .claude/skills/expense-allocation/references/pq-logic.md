# Power Query ロジック（現行 = references/Section1.m）

最終ロジック修正: 2026/10/8（PQ_Alloc_Draft・PQ_PostingByUnitID を同月複数開催対応に）

## 依存関係
```
TargetMonth(名前付き範囲) → PQ_TargetMonth
T_Event → PQ_EventBase → PQ_TotalDaysByMonth
T_Fund + T_Fund_NoAlloc → PQ_FundCumByMonth
T_Fixed → PQ_Fixed → PQ_FixedSum
上記すべて → PQ_Alloc_Draft ─┬→ PQ_CloseTarget（06シート）
                             └→ PQ_Alloc_WithUnitID(+T_EventPostMap) → PQ_PostingByUnitID（07シート）
PQ_Alloc_Draft は 05 シートにも出力
```

## 各クエリ

| # | クエリ | 処理 | 出力 |
|---|---|---|---|
| 1 | PQ_TargetMonth | TargetMonth 先頭セル → 日付化 → `Date.StartOfMonth` | 値 |
| 2 | PQ_EventBase | 案件ID空行除外 / 案件ID・開催ID・案件コード・備考を text 化 / 計上月→`計上月_Date`(月初) / 開始日・終了日: "0000"含む or null → null / 開催日数 null→0 | 接続のみ |
| 3 | PQ_Fixed | T_Fixed 読込。空なら型付き空表（残額・残日数（終了）列は無い）。案件ID・開催ID・品目コードを text 化 | 接続のみ |
| 4 | PQ_FixedSum | 案件ID×品目コードで 確定済み合計=Σ計上額（確定）, 確定済み日数=Σ開催日数 | 接続のみ |
| 5 | PQ_FundCumByMonth | T_Fund と T_Fund_NoAlloc を Combine → 4列(案件ID, 計上月, 品目コード, 金額)選択 → 品目コード null/空/"ナシ" 除外 → 計上月_Date ≤ 対象月 → 案件ID×品目コードで Σ金額 = 原資累計 | 接続のみ |
| 6 | PQ_TotalDaysByMonth | 案件IDごとに全開催の開催日数合計 = 総開催日数（月で絞らない） | 接続のみ |
| 7 | PQ_Alloc_Draft | 按分計算（下記） | 05 シート |
| 8 | PQ_CloseTarget | Alloc_Draft を T_Fixed 18列形式に変換 | 06 シート |
| 9 | PQ_Alloc_WithUnitID | 開催IDで T_EventPostMap を左結合（計上単位ID, 店舗名）、`計上単位ID未設定` = 計上単位ID が null、`残額（計上月毎終了）` = 残額 − 計上額（案） | 接続のみ |
| 10 | PQ_PostingByUnitID | 計上月=対象月 → 計上単位ID×店舗名×品目コードで集計 | 07 シート |

## PQ_Alloc_Draft 計算手順

1. `FixedIDs` = T_Fixed の開催ID一覧（確定済み）
2. `残日数`（案件ごと）= Σ開催日数 where 計上月_Date ≥ 対象月 AND 開催ID≠"" AND 開催ID∉FixedIDs AND 開催日数>0
3. 対象開催 = 計上月_Date = 対象月 AND 開催ID∉FixedIDs AND 開催日数>0
   （※ここでは開催ID空欄チェックは無い）
4. 総開催日数・残日数を案件IDで結合
5. その案件の原資にある全品目コードとクロス結合（開催 × 品目コード）
6. 原資累計を結合し、null または ≤0 の行を除外
7. 確定済み合計・確定済み日数を結合、null→0（原資累計, 総開催日数, 確定済み合計, 確定済み日数, 残日数）
8. `残額` = 原資累計 − 確定済み合計（案件全体・対象月開始時点）
9. 案件ID×品目コードごとに、開始日昇順→開催ID昇順で順次計算（List.Accumulate）:
   ```
   残額_i   = 残額 − Σ(前の開催の計上額)
   残日数_i = max(残日数 − Σ(前の開催の開催日数), 0)
   単価_i   = 残日数_i ≤ 0 ? 0 : RoundUp(残額_i / 残日数_i)        ← 1円未満切上げ
   計上額_i = 残日数_i ≤ 開催日数_i ? 残額_i                         ← 最終開催は残額全額（端数吸収）
                                   : min(RoundUp(単価_i × 開催日数_i), 残額_i)
   ```
   各行の「残額」「残日数」はこの _i の値（その開催を計上する直前）に置き換わる
10. 列選択・`計上月_Date`→`計上月` に改名、並び: 案件ID → 品目コード → 開始日 → 開催ID

検算例（2026-10, -10）: 残額 7,253,632−4,911,258=2,342,374, 残日数71 → 石川18日: 単価 32,992, 計上 593,856 → 仙台30日: 残額1,748,518/残日数53 → 単価32,991, 計上989,730 → 残 758,788

## PQ_CloseTarget 変換
- 計上額（確定）= 計上額（案）
- 確定日 = null（手入力）
- 改名: 案件ID(IP管理ID)→案件ID, 原資累計→原資累計（時点）, 総開催日数→総開催日数（時点）, 残額→残額（開始）, 残日数→残日数（開始）, 単価（案）→単価
- 残額（計上月毎終了）= 残額（開始）− 計上額（確定）
- 残日数（計上月毎終了）= max(残日数（開始）− 開催日数, 0)
- 列順 = T_Fixed の18列。確定済み合計・確定済み日数・計上額（案）は落ちる

## PQ_PostingByUnitID 集計
- 計上額合計 = Σ計上額（案）
- 残額（計上単位ID毎）= 案件ごとに min(残額（計上月毎終了）) を取り合計（同案件の重複加算防止）
- 開催ID一覧 = 重複除去して ", " 連結
- 並び: 計上単位ID → 品目コード
- 解釈: 同月に複数店舗がある場合、開催順で最後の店舗の行の残額が案件の月末残額（縦合計しない）
