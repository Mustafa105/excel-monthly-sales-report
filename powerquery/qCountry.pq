// qCountry: month x country sales, loaded to table tblCountry (sheet Data_Country)
// Change the server name if your SQL Server instance is different.
let
    Source   = Sql.Database("localhost\SQLEXPRESS", "RetailAnalytics"),
    View     = Source{[Schema = "mart", Item = "rpt_month_country"]}[Data],
    Typed    = Table.TransformColumnTypes(View, {
                   {"month_start", type date}, {"country", type text},
                   {"revenue", type number}, {"orders", Int64.Type},
                   {"customers", Int64.Type}, {"units", Int64.Type},
                   {"returned_value", type number}}),
    Sorted   = Table.Sort(Typed, {{"month_start", Order.Ascending}, {"revenue", Order.Descending}})
in
    Sorted
