---
name: expense-allocation
description: 新案件用の経費按分ブック（templates/経費按分管理表_新案件テンプレート.xlsx、Excel + Power Query）を作成・変更・検証するときに使う。原資を開催日数で残額取り崩し按分し、確定台帳・店舗別集計へ締める仕組みのルール（変更する点・しない点を1項目ずつ）、費目別の按分方法、変更履歴を保持する。按分ロジック・費目・列・締め手順の変更指示を受けたら、このスキルのルール表と変更履歴も必ず更新する。
---

# 経費按分ブック（新案件用）スキル

> **毎回の応答で必ず確認すること（ユーザー指示 2026-11-29）**: 名探偵コナンダイナーの作業をしたら、応答の最後に
> 「プレミアム人数（検品後の確定数）と謎解き配布数は分かりましたか？」と毎回たずねる。数字をもらったら
> 04_販売実績 に（月・開催場所=カフェ・指標=プレミアム人数／謎解き配布数）で入力してブックを作り直す。
> あわせて「残りのリース資料（11件中 未受領9件）は入手できましたか？」も毎回たずねる（2026-11-29 追加）。
> 受領したら 07_固定資産（固定資産台帳CSV）とリース料計算書を照合して反映する。

- テンプレート: `templates/経費按分管理表_新案件テンプレート.xlsx`（リポジトリ直下）
- 出発点: 呪術廻戦2期展ブック（経費按分管理表②_26.11.1.xlsx）の仕組みをそのまま引き継ぎ、データを空にしたもの（2026-11-29）
- 旧案件（呪術廻戦2期展）の内容は git 履歴の `jujutsu-expense-allocation` スキルにある（コミット「Add expense allocation skill capturing the current workbook state」）

## 進め方（ユーザーと合意済みの順番）

1. **費目マスタを決める**（費目ごとの按分方法・対象開催/期間・端数処理）← 現在ここ。`references/rules.md` の H 章
2. 入力欄を作る（原資に「費目」列。品目コードが無い項目は費目で振り分け）
3. 開催表の扱い（総日数の増減・同月2か所以上）を確認・確定
4. Power Query を費目別計算に改修
5. 仮データで検算（`scripts/simulate_alloc.py`）し、スキル・テンプレートを確定

## 変更指示を受けたときの手順

- `references/rules.md` の該当ルールを特定 → 状態を `変更済(日付)` にし、現行を書き換え、変更前を残す
- 指示で触れていないルールは **`現行維持` のまま一切変えない**。影響しうるものは「影響確認」欄へ
- 新しいルールは `新規(日付)` で追加
- `references/changelog.md` に日付・指示・ルールNo・影響を追記
- ロジック変更 → `references/pq-logic.md`・`references/Section1.m`・`scripts/simulate_alloc.py` を同時更新し再計算確認
- 構造変更（列・シート・テーブル）→ `references/workbook-structure.md` を更新

## xlsx の編集方法（重要）

- **openpyxl で保存しない**。保存すると Power Query（customXml の DataMashup）・クエリ接続・データ検証拡張が消える
- 変更は xlsx を展開して XML を直接編集 → 再 zip する（`[Content_Types].xml` を先頭に）。編集後は
  `scripts/extract_m.py` で M コードが残っていることを確認し、`soffice --headless --convert-to pdf` で開けることを確認
- 読むだけなら openpyxl（`data_only=True` でキャッシュ値）で可
- テンプレートは fullCalcOnLoad=1。Excel で開くと再計算される。Power Query は Excel で「すべて更新」してもらう

## 参照ファイル

| ファイル | 内容 |
|---|---|
| `references/rules.md` | **ルール一覧（変更する点・しない点）＋費目別按分（H章）** |
| `references/workbook-structure.md` | シート・テーブル・列・数式の一覧（テンプレート時点） |
| `references/pq-logic.md` | Power Query 10本の処理と按分計算式・端数処理 |
| `references/Section1.m` | テンプレート埋め込みの実 M コード |
| `references/conan-workbook.md` | **コナン案件の数式版ブック（会計事務所提出シート含む）の構成と計算式** |
| `scripts/build_conan_workbook.py` | コナン案件ブックの生成スクリプト |
| `references/conan-diner.md` | 名探偵コナンダイナー案件の情報・費目対応・確認待ち事項 |
| `references/changelog.md` | 変更履歴 |
| `scripts/simulate_alloc.py` | 按分ロジックの Python 再現・05 シート突合 |
| `scripts/extract_m.py` | xlsx から M コード抽出 |

## 注意
- 実データ（金額・取引先）は社内情報。外部サービスに送らない
