// ============================================================================
// Query name : q_Suppliers
// Load to    : Table, existing worksheet  =Reference_Data!$A$5
// Purpose    : Supplier master list (one row per supplier). The Aliases column
//              holds alternative spellings separated by a pipe character "|".
// ============================================================================
let
    Source  = Csv.Document(File.Contents(p_DataFolder & "suppliers.csv"),
                  [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Headers  = Table.TransformColumnNames(Promoted, Text.Trim),
    Cleaned  = Table.TransformColumns(Headers, {
                   {"Supplier_ID",   fnCleanText, type text},
                   {"Supplier_Name", fnCleanText, type text},
                   {"Region",        fnCleanText, type text},
                   {"Aliases",       fnCleanText, type text}}),
    NonBlank = Table.SelectRows(Cleaned, each [Supplier_Name] <> null)
in
    NonBlank
