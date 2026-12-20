// ============================================================================
// Query name : fnCleanText          (custom function)
// Load to    : Connection only
// Purpose    : Trim, remove non-printing characters, collapse repeated spaces.
//              Returns null (not "") when nothing is left, so "missing" checks
//              only have to test for null.
// ============================================================================
(txt as nullable text) as nullable text =>
let
    Replaced = if txt = null then null
               else Text.Replace(Text.Replace(txt, "#(00A0)", " "), "#(tab)", " "),
    Cleaned  = if Replaced = null then null else Text.Trim(Text.Clean(Replaced)),
    Parts    = if Cleaned = null then {} else List.Select(Text.Split(Cleaned, " "), each _ <> ""),
    Joined   = if Cleaned = null then null else Text.Combine(Parts, " "),
    Result   = if Joined = "" then null else Joined
in
    Result
