---
name: jujutsu-expense-allocation
description: 呪術廻戦2期展（案件ID 20250912-0020）の経費按分ブック「経費按分管理表②」(Excel + Power Query) を読み込み・検証・変更するときに使う。原資(T_Fund)を開催日数で残額取り崩し按分し、確定台帳(T_Fixed)・店舗別集計へ締める仕組みの現行ルール、変更履歴、変更しない点を保持する。按分ロジック・列・締め手順の変更指示を受けたら、このスキルのルール表と変更履歴も必ず更新する。
---

# 呪術廻戦2期展 経費按分ブック スキル

基準ファイル: `経費按分管理表②_26.11.1.xlsx`（2026-11-28 読込。対象月 2026-10 締め後の状態）

## このスキルの使い方

1. **ブックを受け取ったら** まず構造と数値を確認する
   - `python3 -I scripts/extract_m.py <xlsx> <出力.m>` で埋め込み Power Query を取り出し、`references/Section1.m` と差分確認
   - `python3 -I scripts/simulate_alloc.py <xlsx> [--month YYYY-MM] [--pre-close]` で按分を再計算し、05 シートのキャッシュ値と突合
     （`--pre-close` は確定台帳から対象月の行を除いて「締め前」を再現する）
2. **変更指示を受けたら**
   - `references/rules.md` の該当ルール番号を特定し、変更前／変更後を明記して更新（状態を「変更済」に）
   - 指示で触れていないルールは **状態「現行維持」のまま一切変えない**。影響が及ぶ可能性があるものは「影響確認」欄に書く
   - `references/changelog.md` に日付・指示内容・変更ルール番号・影響を追記
   - ロジック変更なら `references/pq-logic.md`、`references/Section1.m`（新コード）、`scripts/simulate_alloc.py` を同時に更新し、再計算結果を確認
   - 構造変更（列・シート・テーブル）なら `references/workbook-structure.md` を更新
3. **数値の基準** は `references/data-snapshot.md`（2026-10 締め後）。新しいブックで数値が変わったらスナップショットを更新し、旧値との差を changelog に残す

## 参照ファイル

| ファイル | 内容 |
|---|---|
| `references/rules.md` | **ルール一覧（変更する点・しない点を1項目ずつ）** ← 最重要 |
| `references/workbook-structure.md` | シート・テーブル・列・数式の一覧 |
| `references/pq-logic.md` | Power Query 10本の処理と按分計算式・端数処理 |
| `references/Section1.m` | ブック埋め込みの実 M コード（現行版） |
| `references/data-snapshot.md` | 現時点のデータ状態（開催・原資・確定台帳・残高）と気付き事項 |
| `references/changelog.md` | 変更履歴 |
| `scripts/simulate_alloc.py` | 按分ロジックの Python 再現・突合 |
| `scripts/extract_m.py` | xlsx から M コード抽出 |

## 仕組みの要約（現行）

- 按分単位は **案件ID × 品目コード**。原資は在庫原資 `T_Fund` のみ（非在庫 `T_Fund_NoAlloc` は品目コード列が無く按分対象外）
- 対象月 `TargetMonth`（01_設定!B1）までの原資累計 − 確定済み合計 = 残額
- 残日数 = 対象月以降・未確定・開催日数>0 の開催日数合計
- 対象月の開催を開始日→開催ID順に、単価 = 切上(残額÷残日数)、計上額 = 単価×開催日数（最後の開催は残額全額）で順次取り崩す
- 05_按分案 → 06_締め対象（04_確定台帳へ値貼り）→ 07_店舗別集計（04_確定台帳(店舗別集計)へ値貼り）

## 注意

- ブックの実データ（金額・取引先）は社内情報。外部サービスに送らない
- xlsx を読むときは `openpyxl`（`data_only=True` でキャッシュ値）。PQ は Excel でしか再更新できないため、変更後の数値は simulate_alloc.py で事前確認し、ユーザーに Excel で「すべて更新」してもらう
