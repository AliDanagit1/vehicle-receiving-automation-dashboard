// ============================================================================
// Query name : q_Exceptions
// Load to    : Table, existing worksheet  =Exceptions!$A$4
// Purpose    : Final table #2 - every record that is NOT approved
//              (Rejected, Needs Review, Duplicate), with its Exception_Reason.
//              Sorted so the most serious problems are at the top.
// ============================================================================
let
    Source      = q_CleanVehicleData,
    NotApproved = Table.SelectRows(Source, each [Status] <> "Approved"),
    WithOrder   = Table.AddColumn(NotApproved, "Sort_Order",
                    each if [Status] = "Rejected" then 1 else if [Status] = "Needs Review" then 2 else 3, Int64.Type),
    Sorted      = Table.Sort(WithOrder, {{"Sort_Order", Order.Ascending}, {"Source_Row", Order.Ascending}}),
    Result      = Table.RemoveColumns(Sorted, {"Sort_Order"})
in
    Result
