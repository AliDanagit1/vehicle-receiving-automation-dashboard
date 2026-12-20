// ============================================================================
// Query name : q_SupplierAliases
// Load to    : Connection only
// Purpose    : Turns the supplier master into a lookup: one row per spelling
//              (the official name + every alias), each with a comparison key.
// ============================================================================
let
    Source   = q_Suppliers,
    // the official name counts as an alias too
    WithList = Table.AddColumn(Source, "AliasList",
                   each List.Combine({{_[Supplier_Name]},
                                      if _[Aliases] = null then {} else Text.Split(_[Aliases], "|")}),
                   type list),
    Expanded = Table.ExpandListColumn(WithList, "AliasList"),
    Keyed    = Table.AddColumn(Expanded, "Alias_Key", each fnSupplierKey([AliasList]), type nullable text),
    Selected = Table.SelectColumns(Keyed, {"Supplier_ID", "Supplier_Name", "Alias_Key"}),
    NoNulls  = Table.SelectRows(Selected, each [Alias_Key] <> null),
    // one row per key, otherwise the join in q_CleanVehicleData would duplicate records
    Result   = Table.Distinct(NoNulls, {"Alias_Key"})
in
    Result
