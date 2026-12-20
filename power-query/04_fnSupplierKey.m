// ============================================================================
// Query name : fnSupplierKey        (custom function)
// Load to    : Connection only
// Purpose    : Builds a comparison key so that "Atlas Motors, LLC",
//              "ATLAS  MOTORS LLC" and " atlas motors llc " all become the same
//              text. Used for BOTH the raw data and the supplier alias list.
// ============================================================================
(txt as nullable text) as nullable text =>
let
    Clean   = fnCleanText(txt),
    Upper   = if Clean = null then null else Text.Upper(Clean),
    NoPunct = if Upper = null then null else Text.Remove(Upper, {".", ",", "'", """", "`"}),
    Spaced  = if NoPunct = null then null
              else Text.Replace(Text.Replace(Text.Replace(Text.Replace(NoPunct, "-", " "), "_", " "), "/", " "), "&", " AND "),
    Result  = fnCleanText(Spaced)
in
    Result
