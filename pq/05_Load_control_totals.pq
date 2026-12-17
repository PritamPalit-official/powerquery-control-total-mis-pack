// Power Query (M) - External Control Totals Loader (control_totals.csv)
let
    pControlFile = Excel.CurrentWorkbook(){[Name="pControlTotalsPath"]}[Content]{0}[Column1],
    RawCsv = Csv.Document(File.Contents(pControlFile), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(RawCsv, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {
        {"SourceFile", type text},
        {"Layout", type text},
        {"Region", type text},
        {"FileMonth", type text},
        {"ExpectedRevenue", type number},
        {"ExpectedReturns", type number},
        {"ExpectedOrders", Int64.Type},
        {"ExpectedLines", Int64.Type}
    })
in
    Typed
