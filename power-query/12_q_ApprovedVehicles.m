// ============================================================================
// Query name : q_ApprovedVehicles
// Load to    : Table, existing worksheet  =Cleaned_Data!$A$4
// Purpose    : Final table #1 - records with Status = "Approved".
//              (Exception_Reason is always empty here, so it is dropped.)
// ============================================================================
let
    Source   = q_CleanVehicleData,
    Approved = Table.SelectRows(Source, each [Status] = "Approved"),
    Result   = Table.RemoveColumns(Approved, {"Exception_Reason"})
in
    Result
