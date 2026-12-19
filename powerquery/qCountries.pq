// qCountries: list for the Country drop-down, loaded to table tblCountries (sheet Lists)
// Built from qCountry, so a new country appears in the drop-down automatically after refresh.
let
    Source    = qCountry,
    Countries = List.Sort(List.Distinct(Source[country])),
    WithAll   = {"All countries"} & Countries,
    AsTable   = Table.FromList(WithAll, Splitter.SplitByNothing(), {"country"})
in
    AsTable
