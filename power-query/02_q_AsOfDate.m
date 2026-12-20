// ============================================================================
// Query name : q_AsOfDate
// Load to    : Connection only
// Purpose    : The date used to decide whether a receiving date is "in the future".
//              Default = today. To reproduce the results in TEST_CASES.md exactly,
//              replace the Source line with:   Source = #date(2026, 12, 20)
// ============================================================================
let
    Source = Date.From(DateTime.LocalNow())
in
    Source
