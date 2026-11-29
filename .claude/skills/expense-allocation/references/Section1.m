section Section1;

shared PQ_EventBase = let
    Source = Excel.CurrentWorkbook(){[Name="T_Event"]}[Content],
    
    // 空行を除外（案件IDがnullまたは空の行を除外）
    RemoveEmptyRows = Table.SelectRows(Source, each 
        [#"案件ID(IP管理ID)"] <> null 
        and Text.Trim(Text.From([#"案件ID(IP管理ID)"])) <> ""
    ),
    
    // 型変換
    Typed = Table.TransformColumnTypes(RemoveEmptyRows, {
        {"案件ID(IP管理ID)", type text},
        {"開催ID", type text},
        {"案件コード", type text},
        {"備考", type text}
    }),
    
    // 計上月を月初日付に正規化
    AddNormalizedMonth = Table.AddColumn(Typed, "計上月_Date", each 
        let
            raw = [#"計上月(YYYY-MM)"],
            dt = if raw is datetime then DateTime.Date(raw)
                 else if raw is date then raw
                 else try Date.FromText(Text.Start(Text.From(raw), 10)) otherwise null
        in
            if dt <> null then Date.StartOfMonth(dt) else null
    , type date),
    
    // 開始日の無効値を null に変換
    CleanStartDate = Table.TransformColumns(AddNormalizedMonth, {
        {"開始日", each 
            let txt = Text.From(_)
            in
                if Text.Contains(txt, "0000") or _ = null then null
                else if _ is datetime then DateTime.Date(_)
                else if _ is date then _
                else try Date.FromText(Text.Start(txt, 10)) otherwise null
        , type nullable date}
    }),
    
    // 終了日の無効値を null に変換
    CleanEndDate = Table.TransformColumns(CleanStartDate, {
        {"終了日", each 
            let txt = Text.From(_)
            in
                if Text.Contains(txt, "0000") or _ = null then null
                else if _ is datetime then DateTime.Date(_)
                else if _ is date then _
                else try Date.FromText(Text.Start(txt, 10)) otherwise null
        , type nullable date}
    }),
    
    // 開催日数の null を 0 に
    EnsureDays = Table.TransformColumns(CleanEndDate, {
        {"開催日数", each if _ = null then 0 else _, Int64.Type}
    })
in
    EnsureDays
;

shared PQ_FundCumByMonth = let
    // 在庫原資テーブル
    FundSource = Excel.CurrentWorkbook(){[Name="T_Fund"]}[Content],
    
    // 非在庫原資テーブル（T_Fund_NoAlloc）
    FundNoAllocSource = try Excel.CurrentWorkbook(){[Name="T_Fund_NoAlloc"]}[Content] otherwise #table({}, {}),
    
    // 結合
    CombinedRaw = if Table.IsEmpty(FundNoAllocSource) then FundSource
        else Table.Combine({FundSource, FundNoAllocSource}),
    
    // 必要列のみ抽出
    Selected = Table.SelectColumns(CombinedRaw, {"案件ID(IP管理ID)", "計上月(YYYY-MM)", "品目コード", "金額(税抜)"}),
    
    // 品目コードが空欄・null・"ナシ"のものを除外
    FilteredItemCode = Table.SelectRows(Selected, each 
        [品目コード] <> null 
        and Text.Trim(Text.From([品目コード])) <> "" 
        and Text.Upper(Text.From([品目コード])) <> "ナシ"
    ),
    
    // 計上月を月初日付に正規化
    AddNormalizedMonth = Table.AddColumn(FilteredItemCode, "計上月_Date", each 
        let
            raw = [#"計上月(YYYY-MM)"],
            dt = if raw is datetime then DateTime.Date(raw)
                 else if raw is date then raw
                 else try Date.FromText(Text.Start(Text.From(raw), 10)) otherwise null
        in
            if dt <> null then Date.StartOfMonth(dt) else null
    , type date),
    
    // 対象月以前をフィルタ
    TargetMonth = PQ_TargetMonth,
    Filtered = Table.SelectRows(AddNormalizedMonth, each [計上月_Date] <> null and [計上月_Date] <= TargetMonth),
    
    // 案件ID × 品目コード単位で金額累計
    Grouped = Table.Group(Filtered, {"案件ID(IP管理ID)", "品目コード"}, {
        {"原資累計", each List.Sum([#"金額(税抜)"]), type number}
    })
in
    Grouped
;

shared PQ_TotalDaysByMonth = let Source = PQ_EventBase, ToNum = (v) => let n = try Number.From(v) otherwise 0 in if n = null then 0 else n, Grouped = Table.Group(Source, {"案件ID(IP管理ID)"}, {{"総開催日数", (t) => List.Sum(List.Transform(Table.Column(t, "開催日数"), ToNum)), Int64.Type}}) in Grouped;

shared PQ_Alloc_Draft = let
    EventBase   = PQ_EventBase,
    FundCum     = PQ_FundCumByMonth,
    DaysCum     = PQ_TotalDaysByMonth,
    FixedSum    = PQ_FixedSum,
    TargetMonth = PQ_TargetMonth,
    Fixed       = PQ_Fixed,

    ToNum = (v) => let n = try Number.From(v) otherwise 0 in if n = null then 0 else n,
    ToTxt = (v) => if v = null then "" else Text.From(v),

    // 確定済みの開催ID一覧
    FixedIDs = if Table.IsEmpty(Fixed) then {} else List.Transform(Table.Column(Fixed, "開催ID"), ToTxt),

    // 残日数：対象月以降・未確定・開催日数>0 の開催日数を案件ごとに合計
    RemainEvents = Table.SelectRows(EventBase, (r) => r[計上月_Date] <> null and r[計上月_Date] >= TargetMonth and ToTxt(r[開催ID]) <> "" and not List.Contains(FixedIDs, ToTxt(r[開催ID])) and ToNum(r[開催日数]) > 0),
    RemainDays = Table.Group(RemainEvents, {"案件ID(IP管理ID)"}, {{"残日数", (t) => List.Sum(List.Transform(Table.Column(t, "開催日数"), ToNum)), Int64.Type}}),

    // 対象月・未確定・開催日数>0 の開催
    TargetEvents = Table.SelectRows(EventBase, (r) => r[計上月_Date] = TargetMonth),
    Unconfirmed  = Table.SelectRows(TargetEvents, (r) => not List.Contains(FixedIDs, ToTxt(r[開催ID]))),
    HasDays      = Table.SelectRows(Unconfirmed, (r) => ToNum(r[開催日数]) > 0),

    MergedDays     = Table.NestedJoin(HasDays, {"案件ID(IP管理ID)"}, DaysCum, {"案件ID(IP管理ID)"}, "DaysData", JoinKind.LeftOuter),
    ExpandedDays   = Table.ExpandTableColumn(MergedDays, "DaysData", {"総開催日数"}),
    MergedRemain   = Table.NestedJoin(ExpandedDays, {"案件ID(IP管理ID)"}, RemainDays, {"案件ID(IP管理ID)"}, "RemainData", JoinKind.LeftOuter),
    ExpandedRemain = Table.ExpandTableColumn(MergedRemain, "RemainData", {"残日数"}),

    ItemCodes = Table.Distinct(Table.SelectColumns(FundCum, {"案件ID(IP管理ID)", "品目コード"})),
    CrossJoin = Table.NestedJoin(ExpandedRemain, {"案件ID(IP管理ID)"}, ItemCodes, {"案件ID(IP管理ID)"}, "ItemData", JoinKind.LeftOuter),
    Expanded  = Table.ExpandTableColumn(CrossJoin, "ItemData", {"品目コード"}),

    Merged1          = Table.NestedJoin(Expanded, {"案件ID(IP管理ID)", "品目コード"}, FundCum, {"案件ID(IP管理ID)", "品目コード"}, "FundData", JoinKind.LeftOuter),
    Expanded1        = Table.ExpandTableColumn(Merged1, "FundData", {"原資累計"}),
    FilteredWithFund = Table.SelectRows(Expanded1, (r) => r[原資累計] <> null and r[原資累計] > 0),

    AddTempID     = Table.AddColumn(FilteredWithFund, "案件ID", (r) => r[#"案件ID(IP管理ID)"], type text),
    MergedFixed   = Table.NestedJoin(AddTempID, {"案件ID", "品目コード"}, FixedSum, {"案件ID", "品目コード"}, "FixedData", JoinKind.LeftOuter),
    ExpandedFixed = Table.ExpandTableColumn(MergedFixed, "FixedData", {"確定済み合計", "確定済み日数"}),
    ReplaceNulls  = Table.ReplaceValue(ExpandedFixed, null, 0, Replacer.ReplaceValue, {"原資累計", "総開催日数", "確定済み合計", "確定済み日数", "残日数"}),

    // ===== 【修正箇所】ここから =====
    // 案件全体の残額（対象月の開始時点）
    AddRemaining    = Table.AddColumn(ReplaceNulls, "残額", (r) => r[原資累計] - r[確定済み合計], type number),
    AddPlaceholders = Table.AddColumn(Table.AddColumn(AddRemaining, "単価（案）", each null, type number), "計上額（案）", each null, type number),

    // 同じ 案件×品目コード の開催を開始日順に並べ、前の開催の計上額・日数を差し引きながら順番に計算
    SeqCalc = (t as table) as table =>
        let
            s   = Table.Sort(t, {{"開始日", Order.Ascending}, {"開催ID", Order.Ascending}}),
            acc = List.Accumulate(Table.ToRecords(s), [Amt = 0, Days = 0, Out = {}], (st, r) =>
                let
                    remAmt  = r[残額] - st[Amt],
                    remDays = List.Max({ToNum(r[残日数]) - st[Days], 0}),
                    d       = ToNum(r[開催日数]),
                    price   = if remDays <= 0 then 0 else Number.RoundUp(remAmt / remDays),
                    amt     = if remDays <= d then remAmt else List.Min({Number.RoundUp(price * d), remAmt}),
                    newRec  = r & [残額 = remAmt, 残日数 = remDays, #"単価（案）" = price, #"計上額（案）" = amt]
                in
                    [Amt = st[Amt] + amt, Days = st[Days] + d, Out = st[Out] & {newRec}]
            )
        in
            Table.FromRecords(acc[Out], Value.Type(s)),

    GroupedSeq = Table.Group(AddPlaceholders, {"案件ID(IP管理ID)", "品目コード"}, {{"Rows", each SeqCalc(_), Value.Type(AddPlaceholders)}}),
    AddAmount  = if Table.IsEmpty(AddPlaceholders) then AddPlaceholders else Table.Combine(GroupedSeq[Rows]),
    // ===== 【修正箇所】ここまで =====

    RemoveTemp = Table.RemoveColumns(AddAmount, {"案件ID"}),
    Selected   = Table.SelectColumns(RemoveTemp, {"案件ID(IP管理ID)", "開催ID", "案件コード", "計上月_Date", "品目コード", "開始日", "終了日", "開催日数", "原資累計", "確定済み合計", "残額", "総開催日数", "確定済み日数", "残日数", "単価（案）", "計上額（案）", "備考"}),
    Renamed    = Table.RenameColumns(Selected, {{"計上月_Date", "計上月"}}),
    Sorted     = Table.Sort(Renamed, {{"案件ID(IP管理ID)", Order.Ascending}, {"品目コード", Order.Ascending}, {"開始日", Order.Ascending}, {"開催ID", Order.Ascending}})
in
    Sorted
;

shared PQ_CloseTarget = let Source = PQ_Alloc_Draft, ToNum = (v) => let n = try Number.From(v) otherwise 0 in if n = null then 0 else n, AddFixedColumns = Table.AddColumn(Source, "計上額（確定）", (r) => ToNum(r[#"計上額（案）"]), type number), AddConfirmDate = Table.AddColumn(AddFixedColumns, "確定日", (r) => null, type date), Renamed = Table.RenameColumns(AddConfirmDate, { {"案件ID(IP管理ID)", "案件ID"}, {"原資累計", "原資累計（時点）"}, {"総開催日数", "総開催日数（時点）"}, {"残額", "残額（開始）"}, {"残日数", "残日数（開始）"}, {"単価（案）", "単価"}}), AddRemainingAmountEnd = Table.AddColumn(Renamed, "残額（計上月毎終了）", (r) => ToNum(r[#"残額（開始）"]) - ToNum(r[#"計上額（確定）"]), type number), AddRemainingDaysEnd = Table.AddColumn(AddRemainingAmountEnd, "残日数（計上月毎終了）", (r) => List.Max({ToNum(r[#"残日数（開始）"]) - ToNum(r[開催日数]), 0}), Int64.Type), Selected = Table.SelectColumns(AddRemainingDaysEnd, { "案件ID", "開催ID", "品目コード", "計上月", "開始日", "終了日", "開催日数", "原資累計（時点）", "総開催日数（時点）", "残額（開始）", "残額（計上月毎終了）", "残日数（開始）", "残日数（計上月毎終了）", "単価", "計上額（確定）", "確定日", "備考", "案件コード"}) in Selected;

shared PQ_TargetMonth = let
    Source = Excel.CurrentWorkbook(){[Name="TargetMonth"]}[Content],
    // テーブルから最初の値を取得
    TargetMonthRaw = Source{0}[Column1],
    
    // 日付型を月初日に正規化
    TargetMonth = Date.StartOfMonth(
        if TargetMonthRaw is datetime then DateTime.Date(TargetMonthRaw)
        else if TargetMonthRaw is date then TargetMonthRaw
        else Date.FromText(Text.Start(Text.From(TargetMonthRaw), 10))
    )
in
    TargetMonth
;

shared PQ_Fixed = let
    Source = Excel.CurrentWorkbook(){[Name="T_Fixed"]}[Content],
    
    // 空テーブルでも正しい型で返す
    Result = if Table.IsEmpty(Source) then
        Table.FromRecords({}, type table [
            案件ID = text, 開催ID = text, 品目コード = text, 計上月 = date,
            開始日 = date, 終了日 = date, 開催日数 = Int64.Type, 
            #"原資累計（時点）" = number, #"総開催日数（時点）" = number,
            #"残額（開始）" = number, #"残日数（開始）" = number,
            単価 = number, #"計上額（確定）" = number, 確定日 = date, 
            備考 = text, 案件コード = text
        ])
    else
        Table.TransformColumnTypes(Source, {
            {"案件ID", type text},
            {"開催ID", type text},
            {"品目コード", type text}
        })
in
    Result
;

shared PQ_Alloc_WithUnitID = let
    Source = PQ_Alloc_Draft,
    EventPostMap = Excel.CurrentWorkbook(){[Name="T_EventPostMap"]}[Content],
    
    // 店舗マップを結合
    Merged = Table.NestedJoin(Source, {"開催ID"}, EventPostMap, {"開催ID"}, "MapData", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "MapData", {"計上単位ID(店舗別数字ID)", "店舗名"}),
    
    // 計上単位ID未設定フラグ
    AddFlag = Table.AddColumn(Expanded, "計上単位ID未設定", each 
        [#"計上単位ID(店舗別数字ID)"] = null
    , type logical),
    
    // 残額（計上月毎終了）を追加：残額 - 計上額（案）
    AddRemainingAmountEnd = Table.AddColumn(AddFlag, "残額（計上月毎終了）", each 
        [残額] - [#"計上額（案）"]
    , type number)
in
    AddRemainingAmountEnd
;

shared PQ_PostingByUnitID = let
    Source      = PQ_Alloc_WithUnitID,
    TargetMonth = PQ_TargetMonth,

    // 計上月がターゲット月の行のみ
    Filtered = Table.SelectRows(Source, each [計上月] = TargetMonth),

    // 計上単位ID × 品目コードでグループ化
    Grouped = Table.Group(Filtered, {"計上単位ID(店舗別数字ID)", "店舗名", "品目コード"}, {
        {"計上額合計", each List.Sum([#"計上額（案）"]), type number},
        // 【修正箇所】案件ごとに最後の開催の残額（最小値）を取り、それを合計（同じ案件の残額を重複して足さない）
        {"残額（計上単位ID毎）", (t) => List.Sum(
            Table.Group(t, {"案件ID(IP管理ID)"}, {{"案件末残", each List.Min([#"残額（計上月毎終了）"]), type number}})[案件末残]
        ), type number},
        {"開催ID一覧", each Text.Combine(List.Distinct(List.Transform([開催ID], Text.From)), ", "), type text}
    }),

    // 列順を整理
    Reordered = Table.SelectColumns(Grouped, {
        "計上単位ID(店舗別数字ID)", "店舗名", "品目コード",
        "計上額合計", "残額（計上単位ID毎）", "開催ID一覧"
    }),

    Sorted = Table.Sort(Reordered, {{"計上単位ID(店舗別数字ID)", Order.Ascending}, {"品目コード", Order.Ascending}})
in
    Sorted
;

shared PQ_FixedSum = let
    Source = PQ_Fixed,
    
    // 空の場合は空テーブルを返す
    Result = if Table.IsEmpty(Source) then
        Table.FromRecords({}, type table [
            案件ID = text, 
            品目コード = text, 
            確定済み合計 = number,
            確定済み日数 = Int64.Type
        ])
    else
        // 案件ID × 品目コード単位で確定済み計上額と日数を合計
        Table.Group(Source, {"案件ID", "品目コード"}, {
            {"確定済み合計", each List.Sum([#"計上額（確定）"]), type number},
            {"確定済み日数", each List.Sum([開催日数]), Int64.Type}
        })
in
    Result
;