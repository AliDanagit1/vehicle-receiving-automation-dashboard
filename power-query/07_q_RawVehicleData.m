// ============================================================================
// Query name : q_RawVehicleData
// Load to    : Table, existing worksheet  =Raw_Data!$A$4
// Purpose    : Imports vehicle_receiving_raw.csv exactly as delivered.
//              Everything stays TEXT on purpose - dirty values such as "TBD" or
//              "2026-13-05" must not turn into conversion errors at import time.
// ============================================================================
let
    Source   = Csv.Document(File.Contents(p_DataFolder & "vehicle_receiving_raw.csv"),
                   [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    AllText  = Table.TransformColumnTypes(Promoted, List.Transform(Table.ColumnNames(Promoted), each {_, type text})),
    // drop completely empty lines (e.g. a blank row at the end of the file)
    NoBlankRows = Table.SelectRows(AllText,
                      each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {"", null})))
in
    NoBlankRows
