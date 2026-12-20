// ============================================================================
// Query name : fnNormalizePO        (custom function)
// Load to    : Connection only
// Purpose    : "po-10405", "PO 10405", "PO#10405" -> "PO-10405".
//              Anything that cannot be turned into PO-<digits> is returned
//              upper-cased but otherwise unchanged (e.g. "TBD", "10406"), so the
//              main query can report it as "Invalid PO format".
// ============================================================================
(po as nullable text) as nullable text =>
let
    Clean  = fnCleanText(po),
    Packed = if Clean = null then null
             else Text.Upper(Text.Remove(Clean, {" ", "-", "#", "_", "."})),
    Digits = if Packed = null or Text.Length(Packed) <= 2 then ""
             else Text.Select(Text.Range(Packed, 2), {"0".."9"}),
    IsPoNumber = Packed <> null
                 and Text.StartsWith(Packed, "PO")
                 and Text.Length(Packed) > 2
                 and Text.Length(Digits) = Text.Length(Packed) - 2,
    Result = if Packed = null then null
             else if IsPoNumber then "PO-" & Text.Range(Packed, 2)
             else Packed
in
    Result
