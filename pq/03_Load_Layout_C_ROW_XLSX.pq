// Power Query (M) - Layout C: Rest of World Daily Summary Workbooks (ROW_*.xlsx)
// Scales GBP '000 summaries by 1,000 and preserves Lines = null per Rule R6.
let
    pRawFolder = Excel.CurrentWorkbook(){[Name="pRawFolder"]}[Content]{0}[Column1],
    FolderFiles = Folder.Files(pRawFolder),
    ROWFiles = Table.SelectRows(
        FolderFiles,
        each Text.StartsWith([Name], "ROW_") and Text.EndsWith(Text.Lower([Name]), ".xlsx") and not Text.StartsWith([Name], "~$")
    ),
    LoadEachFile = Table.AddColumn(ROWFiles, "ParsedRows", each
        let
            Wb = Excel.Workbook([Content], null, true),
            SheetData = Wb{[Item="Daily_Summary_GBP000", Kind="Sheet"]}[Data],
            SkippedBanner = Table.Skip(SheetData, 2),
            Promoted = Table.PromoteHeaders(SkippedBanner, [PromoteAllScalars=true]),
            Typed = Table.TransformColumnTypes(Promoted, {
                {"Date", type date},
                {"Country", type text},
                {"Gross_GBP_000", type number},
                {"Returns_GBP_000", type number},
                {"Order_Count", Int64.Type}
            }),
            WithMonth = Table.AddColumn(Typed, "Month", each Date.ToText([Date], "yyyy-MM"), type text),
            WithRev = Table.AddColumn(WithMonth, "Revenue", each Number.Round([Gross_GBP_000] * 1000, 2), type number),
            WithRet = Table.AddColumn(WithRev, "Returns", each Number.Round([Returns_GBP_000] * 1000, 2), type number),
            RenamedOrders = Table.RenameColumns(WithRet, {{"Order_Count", "Orders"}}),
            AddedLines = Table.AddColumn(RenamedOrders, "Lines", each null, Int64.Type)
        in
            Table.SelectColumns(AddedLines, {"Date", "Month", "Country", "Revenue", "Returns", "Orders", "Lines"})
    ),
    Expanded = Table.ExpandTableColumn(LoadEachFile, "ParsedRows", {"Date", "Month", "Country", "Revenue", "Returns", "Orders", "Lines"}),
    AddedRegion = Table.AddColumn(Expanded, "Region", each "Rest of World", type text),
    AddedLayout = Table.AddColumn(AddedRegion, "Layout", each "C", type text),
    RenamedSource = Table.RenameColumns(AddedLayout, {{"Name", "SourceFile"}}),
    Selected = Table.SelectColumns(RenamedSource, {"Date", "Month", "Country", "Region", "Layout", "SourceFile", "Revenue", "Returns", "Orders", "Lines"})
in
    Selected
