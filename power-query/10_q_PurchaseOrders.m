// ============================================================================
// Query name : q_PurchaseOrders
// Load to    : Table, existing worksheet  =Reference_Data!$F$5
// Purpose    : Purchase-order master used to check that a received vehicle
//              belongs to a real, non-cancelled PO of the right supplier.
// ============================================================================
let
    Source   = Csv.Document(File.Contents(p_DataFolder & "purchase_orders.csv"),
                   [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Headers  = Table.TransformColumnNames(Promoted, Text.Trim),
    Cleaned  = Table.TransformColumns(Headers, {
                   {"PO_Number",     fnNormalizePO, type text},
                   {"Supplier_Name", fnCleanText,   type text},
                   {"PO_Date",       each if _ = null then null else try Date.FromText(_, [Culture = "en-US"]) otherwise null, type nullable date},
                   {"Units_Ordered", each if _ = null then null else try Number.FromText(_, "en-US") otherwise null, Int64.Type},
                   {"PO_Status",     each let c = fnCleanText(_) in if c = null then null else Text.Proper(c), type text}}),
    NonBlank = Table.SelectRows(Cleaned, each [PO_Number] <> null),
    Result   = Table.Distinct(NonBlank, {"PO_Number"})
in
    Result
