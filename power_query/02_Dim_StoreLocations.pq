// Query Name: Dim_StoreLocations
// Cleans store names (trims trailing spaces like "New Haven "),
// standardizes state abbreviations BEFORE filtering (critical for NYC stores 849-851
// labeled "NY" and CT stores 865-872 labeled "CT"), then filters to East Region (NY & CT).

let
    Source = Excel.Workbook(File.Contents("C:\Users\Deondre\Downloads\Capstone3_Sample_Sales.xlsx"), null, true),
    StoreLocations_Sheet = Source{[Item="Store Locations", Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(StoreLocations_Sheet, [PromoteAllScalars=true]),
    ChangedTypes = Table.TransformColumnTypes(PromotedHeaders, {
        {"Store Location", type text},
        {"State", type text},
        {"Store ID", Int64.Type}
    }),
    TrimmedText = Table.TransformColumns(ChangedTypes, {
        {"Store Location", Text.Trim, type text},
        {"State", Text.Trim, type text}
    }),
    // Standardize whole-cell state abbreviations BEFORE filtering
    ReplacedNY = Table.ReplaceValue(TrimmedText, "NY", "New York", Replacer.ReplaceValue, {"State"}),
    ReplacedCT = Table.ReplaceValue(ReplacedNY, "CT", "Connecticut", Replacer.ReplaceValue, {"State"}),
    ReplacedME = Table.ReplaceValue(ReplacedCT, "ME", "Maine", Replacer.ReplaceValue, {"State"}),
    ReplacedMA = Table.ReplaceValue(ReplacedME, "MA", "Massachusetts", Replacer.ReplaceValue, {"State"}),
    // Filter to Deondre's Section 11 Assignment: East Region (New York & Connecticut)
    FilteredEastRegion = Table.SelectRows(ReplacedMA, each [State] = "New York" or [State] = "Connecticut")
in
    FilteredEastRegion
