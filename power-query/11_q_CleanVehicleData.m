// ============================================================================
// Query name : q_CleanVehicleData
// Load to    : Connection only   (it feeds q_ApprovedVehicles and q_Exceptions)
// Purpose    : The engine. Cleans every raw record, applies all validation rules
//              and adds Status + Exception_Reason. ONE row per raw row.
//
// Stages
//   1 standardise column names     5 detect duplicates (VIN + date)
//   2 clean text values            6 collect reasons into a list
//   3 normalise supplier, match PO 7 derive Status from the reasons
//   4 convert data types           8 shape + type the output columns
//
// Status rules (highest priority first)
//   Rejected     = Missing VIN | Invalid VIN format | Invalid or negative cost
//   Duplicate    = same VIN + same receiving date as an EARLIER row
//   Needs Review = any other reason
//   Approved     = no reasons at all
// ============================================================================
let
    // ---------------------------------------------------------------- inputs
    Raw           = q_RawVehicleData,
    AsOfDate      = q_AsOfDate,
    SupplierAlias = q_SupplierAliases,
    PurchOrders   = q_PurchaseOrders,

    StdColumns = {"Record_ID", "VIN", "Supplier", "Receiving_Date", "PO_Number", "Make",
                  "Model", "Model_Year", "Cost", "Received_By", "Notes"},

    // ------------------------------------------- 1. standardise column names
    TrimmedHeaders = Table.TransformColumnNames(Raw, Text.Trim),
    Renamed = Table.RenameColumns(TrimmedHeaders, {
                  {"Record ID",       "Record_ID"},
                  {"Supplier Name",   "Supplier"},
                  {"Receiving Date",  "Receiving_Date"},
                  {"PO Number",       "PO_Number"},
                  {"Vehicle Model",   "Model"},
                  {"Model Year",      "Model_Year"},
                  {"Unit Cost (USD)", "Cost"},
                  {"Received By",     "Received_By"}}, MissingField.Ignore),
    Selected = Table.SelectColumns(Renamed, StdColumns, MissingField.UseNull),
    Indexed  = Table.AddIndexColumn(Selected, "Source_Row", 1, 1, Int64.Type),

    // ------------------------------------------------- 2. clean text values
    VinClean = (t as nullable text) as nullable text =>
                   let c = fnCleanText(t) in if c = null then null else Text.Upper(Text.Remove(c, {" "})),
    ProperName = (t as nullable text) as nullable text =>
                   let c = fnCleanText(t) in if c = null then null else Text.Proper(c),
    CleanedText = Table.TransformColumns(Indexed, {
                   {"Record_ID",      fnCleanText,   type nullable text},
                   {"VIN",            VinClean,      type nullable text},
                   {"Supplier",       fnCleanText,   type nullable text},
                   {"Receiving_Date", fnCleanText,   type nullable text},
                   {"PO_Number",      fnNormalizePO, type nullable text},
                   {"Make",           fnCleanText,   type nullable text},
                   {"Model",          fnCleanText,   type nullable text},
                   {"Model_Year",     fnCleanText,   type nullable text},
                   {"Cost",           fnCleanText,   type nullable text},
                   {"Received_By",    ProperName,    type nullable text},
                   {"Notes",          fnCleanText,   type nullable text}}),

    // ------------------------- 3. normalise supplier names, match purchase orders
    AddSupplierKey = Table.AddColumn(CleanedText, "Supplier_Key", each fnSupplierKey([Supplier]), type nullable text),
    JoinSupplier   = Table.NestedJoin(AddSupplierKey, {"Supplier_Key"}, SupplierAlias, {"Alias_Key"}, "SupplierMatch", JoinKind.LeftOuter),
    ExpandSupplier = Table.ExpandTableColumn(JoinSupplier, "SupplierMatch", {"Supplier_Name"}, {"Supplier_Canonical"}),

    JoinPO   = Table.NestedJoin(ExpandSupplier, {"PO_Number"}, PurchOrders, {"PO_Number"}, "POMatch", JoinKind.LeftOuter),
    ExpandPO = Table.ExpandTableColumn(JoinPO, "POMatch", {"PO_Number", "Supplier_Name", "PO_Status"},
                                                          {"PO_Matched", "PO_Supplier", "PO_Status"}),

    // the PO table may spell the supplier differently too -> map it through the same alias list
    AddPoSupplierKey = Table.AddColumn(ExpandPO, "PO_Supplier_Key", each fnSupplierKey([PO_Supplier]), type nullable text),
    JoinPoSupplier   = Table.NestedJoin(AddPoSupplierKey, {"PO_Supplier_Key"}, SupplierAlias, {"Alias_Key"}, "PoSupplierMatch", JoinKind.LeftOuter),
    ExpandPoSupplier = Table.ExpandTableColumn(JoinPoSupplier, "PoSupplierMatch", {"Supplier_Name"}, {"PO_Supplier_Canonical"}),

    // ------------------------------------------------ 4. convert data types
    AddDate = Table.AddColumn(ExpandPoSupplier, "Date_Value",
                  each if [Receiving_Date] = null then null
                       else try Date.FromText([Receiving_Date], [Culture = "en-US"]) otherwise null,
                  type nullable date),
    AddCost = Table.AddColumn(AddDate, "Cost_Value",
                  each if [Cost] = null then null
                       else try Number.FromText(Text.Remove(Text.Replace(Text.Upper([Cost]), "USD", ""), {"$", ",", " "}), "en-US") otherwise null,
                  type nullable number),
    AddYear = Table.AddColumn(AddCost, "Year_Value",
                  each if [Model_Year] = null then null
                       else try Number.FromText([Model_Year], "en-US") otherwise null,
                  type nullable number),
    AddVinValid = Table.AddColumn(AddYear, "VIN_Valid", each fnIsValidVin([VIN]), type logical),

    // ----------------------------------- 5. detect duplicates (VIN + date)
    AddDupKey = Table.AddColumn(AddVinValid, "Dup_Key",
                  each if [VIN_Valid] and [Date_Value] <> null
                       then [VIN] & "|" & Date.ToText([Date_Value], "yyyy-MM-dd") else null,
                  type nullable text),
    Grouped   = Table.Group(AddDupKey, {"Dup_Key"},
                  {{"Rows", each Table.AddIndexColumn(_, "Occurrence", 1, 1, Int64.Type), type table}}),
    ExpandCols = List.RemoveItems(Table.ColumnNames(AddDupKey), {"Dup_Key"}) & {"Occurrence"},
    WithOcc   = Table.ExpandTableColumn(Grouped, "Rows", ExpandCols),   // Occurrence 1 = first time seen, 2+ = repeat
    Ordered   = Table.Sort(WithOcc, {{"Source_Row", Order.Ascending}}),

    // earliest date on which each valid VIN was received (to spot re-receipts)
    ValidForFirst = Table.SelectRows(Ordered, each [VIN_Valid] and [Date_Value] <> null),
    FirstDates    = Table.Group(ValidForFirst, {"VIN"}, {{"First_Date", each List.Min([Date_Value]), type nullable date}}),
    JoinFirst     = Table.NestedJoin(Ordered, {"VIN"}, FirstDates, {"VIN"}, "FirstMatch", JoinKind.LeftOuter),
    ExpandFirst   = Table.ExpandTableColumn(JoinFirst, "FirstMatch", {"First_Date"}),

    // ------------------------------------ 6. collect every problem found
    AddReasons = Table.AddColumn(ExpandFirst, "Reasons_List", each List.RemoveNulls({
        if [VIN] = null then "Missing VIN" else null,
        if [VIN] <> null and not [VIN_Valid] then "Invalid VIN format" else null,
        if [Cost] = null then "Missing cost" else null,
        if [Cost] <> null and ([Cost_Value] = null or [Cost_Value] <= 0) then "Invalid or negative cost" else null,
        if [Supplier] = null then "Missing supplier" else null,
        if [Supplier] <> null and [Supplier_Canonical] = null then "Unrecognized supplier" else null,
        if [Receiving_Date] = null then "Missing receiving date" else null,
        if [Receiving_Date] <> null and [Date_Value] = null then "Invalid receiving date" else null,
        if [Date_Value] <> null and [Date_Value] > AsOfDate then "Future receiving date" else null,
        if [PO_Number] = null then "Missing PO number" else null,
        if [PO_Number] <> null and not Text.StartsWith([PO_Number], "PO-") then "Invalid PO format" else null,
        if [PO_Number] <> null and Text.StartsWith([PO_Number], "PO-") and [PO_Matched] = null then "PO not found" else null,
        if [PO_Status] = "Cancelled" then "PO cancelled" else null,
        if [PO_Matched] <> null and [Supplier_Canonical] <> null and [PO_Supplier_Canonical] <> null
           and [PO_Supplier_Canonical] <> [Supplier_Canonical] then "Supplier does not match PO" else null,
        if [Model] = null then "Missing vehicle model" else null,
        if [First_Date] <> null and [Date_Value] <> null and [Date_Value] > [First_Date] then "VIN received on another date" else null,
        if [Dup_Key] <> null and [Occurrence] > 1 then "Duplicate VIN and date" else null
    }), type list),

    // ------------------------------- 7. Status + Exception_Reason
    RejectReasons = {"Missing VIN", "Invalid VIN format", "Invalid or negative cost"},
    AddStatus = Table.AddColumn(AddReasons, "Status",
                  each if List.ContainsAny([Reasons_List], RejectReasons) then "Rejected"
                       else if List.Contains([Reasons_List], "Duplicate VIN and date") then "Duplicate"
                       else if not List.IsEmpty([Reasons_List]) then "Needs Review"
                       else "Approved",
                  type text),
    AddReasonText = Table.AddColumn(AddStatus, "Exception_Reason",
                  each if List.IsEmpty([Reasons_List]) then null else Text.Combine([Reasons_List], "; "),
                  type nullable text),

    // ------------------------------------ 8. shape and type the output
    AddSupplierFinal = Table.AddColumn(AddReasonText, "Supplier_Std",
                  each if [Supplier_Canonical] <> null then [Supplier_Canonical] else [Supplier], type nullable text),
    OutputColumns = Table.SelectColumns(AddSupplierFinal,
                  {"Source_Row", "Record_ID", "VIN", "Supplier_Std", "Date_Value", "PO_Number", "Make", "Model",
                   "Year_Value", "Cost_Value", "Received_By", "Notes", "Status", "Exception_Reason"}),
    FinalNames = Table.RenameColumns(OutputColumns, {{"Supplier_Std", "Supplier"}, {"Date_Value", "Receiving_Date"},
                   {"Year_Value", "Model_Year"}, {"Cost_Value", "Cost"}}),
    Typed = Table.TransformColumnTypes(FinalNames, {
                   {"Source_Row", Int64.Type}, {"Record_ID", type text}, {"VIN", type text}, {"Supplier", type text},
                   {"Receiving_Date", type date}, {"PO_Number", type text}, {"Make", type text}, {"Model", type text},
                   {"Model_Year", Int64.Type}, {"Cost", Currency.Type}, {"Received_By", type text},
                   {"Notes", type text}, {"Status", type text}, {"Exception_Reason", type text}}),
    Result = Table.Sort(Typed, {{"Source_Row", Order.Ascending}})
in
    Result
