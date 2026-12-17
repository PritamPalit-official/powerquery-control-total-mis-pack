// Power Query (M) - Layout B: Europe SAP Dispatch Excel Workbooks (EU_*.xlsx)
// Skips 3 metadata banner rows, normalizes SAP-EU headers, and applies Rules R1-R5.
let
    pRawFolder = Excel.CurrentWorkbook(){[Name="pRawFolder"]}[Content]{0}[Column1],
    FolderFiles = Folder.Files(pRawFolder),
    EUFiles = Table.SelectRows(
        FolderFiles,
        each Text.StartsWith([Name], "EU_") and Text.EndsWith(Text.Lower([Name]), ".xlsx") and not Text.StartsWith([Name], "~$")
    ),
    LoadEachFile = Table.AddColumn(EUFiles, "ParsedRows", each
        let
            Wb = Excel.Workbook([Content], null, true),
            SheetData = Wb{[Item="EU_Dispatch_Log", Kind="Sheet"]}[Data],
            SkippedBanner = Table.Skip(SheetData, 3),
            Promoted = Table.PromoteHeaders(SkippedBanner, [PromoteAllScalars=true]),
            Normalized = Table.RenameColumns(Promoted, {
                {"Order_Timestamp", "InvoiceDate"},
                {"Order_Ref", "InvoiceNo"},
                {"Ship_Country", "Country"},
                {"SKU_Code", "StockCode"},
                {"Units", "Quantity"},
                {"Unit_GBP", "UnitPrice"}
            }),
            Typed = Table.TransformColumnTypes(Normalized, {
                {"InvoiceNo", type text},
                {"StockCode", type text},
                {"Quantity", Int64.Type},
                {"InvoiceDate", type datetime},
                {"UnitPrice", type number},
                {"Country", type text}
            }),
            CleanStock = Table.SelectRows(Typed, each
                let
                    Code = Text.Trim([StockCode] ?? ""),
                    Prefix5 = Text.Start(Code, 5),
                    Suffix = Text.Range(Code, 5)
                in
                    Text.Length(Code) >= 5
                    and Text.Length(Text.Select(Prefix5, {"0".."9"})) = 5
                    and Text.Length(Text.Select(Suffix, {"A".."Z", "a".."z"})) = Text.Length(Suffix)
            ),
            ValidPrice = Table.SelectRows(CleanStock, each [UnitPrice] > 0),
            SignedLines = Table.SelectRows(ValidPrice, each
                let
                    IsReturn = Text.StartsWith(Text.Trim([InvoiceNo]), "C")
                in
                    (IsReturn and [Quantity] < 0) or ((not IsReturn) and [Quantity] > 0)
            ),
            WithDate = Table.AddColumn(SignedLines, "Date", each Date.From([InvoiceDate]), type date),
            WithMonth = Table.AddColumn(WithDate, "Month", each Date.ToText([Date], "yyyy-MM"), type text),
            WithRev = Table.AddColumn(WithMonth, "LineRevenue", each if Text.StartsWith([InvoiceNo], "C") then 0 else [Quantity] * [UnitPrice], type number),
            WithRet = Table.AddColumn(WithRev, "LineReturns", each if Text.StartsWith([InvoiceNo], "C") then Number.Abs([Quantity]) * [UnitPrice] else 0, type number),
            WithSaleInv = Table.AddColumn(WithRet, "SaleInvoice", each if Text.StartsWith([InvoiceNo], "C") then null else [InvoiceNo], type text),
            Grouped = Table.Group(WithSaleInv, {"Date", "Month", "Country"}, {
                {"Revenue", each List.Sum([LineRevenue]), type number},
                {"Returns", each List.Sum([LineReturns]), type number},
                {"Orders", each List.Count(List.Distinct(List.RemoveNulls([SaleInvoice]))), Int64.Type},
                {"Lines", each Table.RowCount(_), Int64.Type}
            })
        in
            Grouped
    ),
    Expanded = Table.ExpandTableColumn(LoadEachFile, "ParsedRows", {"Date", "Month", "Country", "Revenue", "Returns", "Orders", "Lines"}),
    AddedRegion = Table.AddColumn(Expanded, "Region", each "Europe", type text),
    AddedLayout = Table.AddColumn(AddedRegion, "Layout", each "B", type text),
    RenamedSource = Table.RenameColumns(AddedLayout, {{"Name", "SourceFile"}}),
    Selected = Table.SelectColumns(RenamedSource, {"Date", "Month", "Country", "Region", "Layout", "SourceFile", "Revenue", "Returns", "Orders", "Lines"})
in
    Selected
