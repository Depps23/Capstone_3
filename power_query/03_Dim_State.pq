// Query Name: Dim_State
// Splits the 3 side-by-side mini-tables in "Management Team" into a clean State dimension
// for East Region (New York -> See Ellefson, Connecticut -> Ellen Lemon, Director -> Ana Jilani).

let
    Source = Excel.Workbook(File.Contents("C:\Users\Deondre\Downloads\Capstone3_Sample_Sales.xlsx"), null, true),
    Mgmt_Sheet = Source{[Item="Management Team", Kind="Sheet"]}[Data],

    // Table 1: Region -> Director (Columns 1 & 2)
    RegionDirectorRaw = Table.SelectColumns(Mgmt_Sheet, {"Column1", "Column2"}),
    RegionDirectorHeaders = Table.PromoteHeaders(RegionDirectorRaw, [PromoteAllScalars=true]),
    RegionDirectorClean = Table.TransformColumns(
        Table.SelectRows(RegionDirectorHeaders, each [Region] <> null and Text.Trim(Text.From([Region])) <> ""),
        {{"Region", each Text.Trim(Text.From(_)), type text}, {"Director", each Text.Trim(Text.From(_)), type text}}
    ),

    // Table 2: State -> Store Manager (Columns 4 & 5)
    StateManagerRaw = Table.SelectColumns(Mgmt_Sheet, {"Column4", "Column5"}),
    StateManagerHeaders = Table.PromoteHeaders(StateManagerRaw, [PromoteAllScalars=true]),
    StateManagerClean = Table.TransformColumns(
        Table.SelectRows(StateManagerHeaders, each [State] <> null and Text.Trim(Text.From([State])) <> ""),
        {{"State", each Text.Trim(Text.From(_)), type text}, {"Store Manager", each Text.Trim(Text.From(_)), type text}}
    ),

    // Table 3: State -> Region (Columns 7 & 8)
    StateRegionRaw = Table.SelectColumns(Mgmt_Sheet, {"Column7", "Column8"}),
    StateRegionHeaders = Table.PromoteHeaders(StateRegionRaw, [PromoteAllScalars=true]),
    StateRegionClean = Table.TransformColumns(
        Table.SelectRows(StateRegionHeaders, each [State] <> null and Text.Trim(Text.From([State])) <> ""),
        {{"State", each Text.Trim(Text.From(_)), type text}, {"Region", each Text.Trim(Text.From(_)), type text}}
    ),

    // Combine into one clean State table
    JoinStateRegion = Table.NestedJoin(StateManagerClean, {"State"}, StateRegionClean, {"State"}, "SR", JoinKind.LeftOuter),
    ExpandRegion = Table.ExpandTableColumn(JoinStateRegion, "SR", {"Region"}, {"Region"}),
    JoinDirector = Table.NestedJoin(ExpandRegion, {"Region"}, RegionDirectorClean, {"Region"}, "RD", JoinKind.LeftOuter),
    ExpandDirector = Table.ExpandTableColumn(JoinDirector, "RD", {"Director"}, {"Regional Director"}),

    // Filter to Section 11 Assignment (East Region: New York & Connecticut)
    FilteredEast = Table.SelectRows(ExpandDirector, each [State] = "New York" or [State] = "Connecticut")
in
    FilteredEast
