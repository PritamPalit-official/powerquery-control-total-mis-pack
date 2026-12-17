// Power Query (M) - Unified fact_sales Query Combining Layouts A, B, and C
let
    Combined = Table.Combine({
        #"01_Load_Layout_A_UK_CSV",
        #"02_Load_Layout_B_EU_XLSX",
        #"03_Load_Layout_C_ROW_XLSX"
    }),
    Typed = Table.TransformColumnTypes(Combined, {
        {"Date", type date},
        {"Month", type text},
        {"Country", type text},
        {"Region", type text},
        {"Layout", type text},
        {"SourceFile", type text},
        {"Revenue", type number},
        {"Returns", type number},
        {"Orders", Int64.Type},
        {"Lines", Int64.Type}
    }),
    Sorted = Table.Sort(Typed, {{"Date", Order.Ascending}, {"Region", Order.Ascending}, {"Country", Order.Ascending}})
in
    Sorted
