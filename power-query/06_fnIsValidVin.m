// ============================================================================
// Query name : fnIsValidVin         (custom function)
// Load to    : Connection only
// Purpose    : TRUE only when the VIN is exactly 17 characters long and every
//              character is A-Z or 0-9, excluding the letters I, O and Q.
//              Expects an already upper-cased VIN (the main query does this).
// ============================================================================
(vin as nullable text) as logical =>
let
    Text1   = if vin = null then "" else vin,
    Allowed = Text.ToList("ABCDEFGHJKLMNPRSTUVWXYZ0123456789"),
    AllOk   = List.AllTrue(List.Transform(Text.ToList(Text1), each List.Contains(Allowed, _))),
    Result  = Text.Length(Text1) = 17 and AllOk
in
    Result
