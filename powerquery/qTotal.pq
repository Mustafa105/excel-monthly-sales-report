// qTotal: monthly totals for "All countries", loaded to table tblTotal (sheet Data_Total)
// A separate query is needed because distinct customers cannot be summed across countries.
let
    Source   = Sql.Database("localhost\SQLEXPRESS", "RetailAnalytics"),
    View     = Source{[Schema = "mart", Item = "rpt_month_total"]}[Data],
    Typed    = Table.TransformColumnTypes(View, {
                   {"month_start", type date},
                   {"revenue", type number}, {"orders", Int64.Type},
                   {"customers", Int64.Type}, {"units", Int64.Type},
                   {"returned_value", type number}}),
    Sorted   = Table.Sort(Typed, {{"month_start", Order.Ascending}})
in
    Sorted
