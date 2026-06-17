let
    Source =
        Excel.Workbook(
            File.Contents("C:\Users\你的帳號\Downloads\屏榮2024年術後止痛統計資料.xlsx"),
            null,
            true
        ),

    MonthSheets =
        Table.SelectRows(
            Source,
            each [Kind] = "Sheet"
                and List.Contains(
                    {"1月","2月","3月","4月","5月","6月","7月","8月","9月","10月","11月","12月"},
                    [Name]
                )
        ),

    CleanOneSheet = (sheetTable as table, sheetName as text) as table =>
        let
            Promoted = Table.PromoteHeaders(sheetTable, [PromoteAllScalars = true]),
            WithDate = Table.AddColumn(Promoted, "日期_clean", each try Date.From([日期]) otherwise null, type nullable date),
            RecordsOnly =
                Table.SelectRows(
                    WithDate,
                    each [日期_clean] <> null
                        and Record.FieldOrDefault(_, "病歷號", null) <> null
                        and Text.Trim(Text.From(Record.FieldOrDefault(_, "病歷號", ""))) <> ""
                ),
            DropOldDate = Table.RemoveColumns(RecordsOnly, {"日期"}),
            RenameDate = Table.RenameColumns(DropOldDate, {{"日期_clean", "日期"}}),
            AddSourceSheet = Table.AddColumn(RenameDate, "來源分頁", each sheetName, type text),
            AddMonth = Table.AddColumn(AddSourceSheet, "月份", each Number.FromText(Text.BeforeDelimiter(sheetName, "月")), Int64.Type),
            AddYear = Table.AddColumn(AddMonth, "年份", each Date.Year([日期]), Int64.Type)
        in
            AddYear,

    AddCleanTable =
        Table.AddColumn(
            MonthSheets,
            "Clean",
            each CleanOneSheet([Data], [Name])
        ),

    Combined = Table.Combine(AddCleanTable[Clean]),

    Reordered =
        Table.ReorderColumns(
            Combined,
            {"年份","月份","來源分頁","日期","年紀","性別","病歷號","科別","手術部位","主治醫師","住院醫師","方法"},
            MissingField.Ignore
        ),

    Types =
        Table.TransformColumnTypes(
            Reordered,
            {
                {"年份", Int64.Type},
                {"月份", Int64.Type},
                {"來源分頁", type text},
                {"日期", type date},
                {"年紀", Int64.Type},
                {"性別", type text},
                {"病歷號", type text},
                {"科別", type text},
                {"手術部位", type text},
                {"主治醫師", type text},
                {"住院醫師", type text},
                {"方法", type text}
            },
            "zh-TW"
        ),

    NoErrors =
        Table.ReplaceErrorValues(
            Types,
            {
                {"年份", null},
                {"月份", null},
                {"來源分頁", null},
                {"日期", null},
                {"年紀", null},
                {"性別", null},
                {"病歷號", null},
                {"科別", null},
                {"手術部位", null},
                {"主治醫師", null},
                {"住院醫師", null},
                {"方法", null}
            }
        )
in
    NoErrors
