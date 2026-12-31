// Query Name: Fact_Sales
// Self-contained query (reads all sheets from the same Excel workbook to avoid Privacy Firewall prompts).
// Combines cleaned Store Sales (NY & CT) + Online Sales (shipped to NY & CT):
//   - Drops the broken Excel VLOOKUP "Category" column from Store Sales (fixes all #N/A Art Supplies errors)
//   - Builds a proper Date column from Year, Month, Day text columns in Online Sales
//   - Tags each row with Sales Channel ("In-Store" vs "Online") so you can slice or combine them

let
    Source = Excel.Workbook(File.Contents("C:\Users\Deondre\Downloads\Capstone3_Sample_Sales.xlsx"), null, true),

    // =========================================================================
    // HELPER: East Region Store Locations (NY & CT) from same workbook
    // =========================================================================
    StoreLoc_Sheet = Source{[Item="Store Locations", Kind="Sheet"]}[Data],
    StoreLoc_Headers = Table.PromoteHeaders(StoreLoc_Sheet, [PromoteAllScalars=true]),
    StoreLoc_Typed = Table.TransformColumnTypes(StoreLoc_Headers, {
        {"Store Location", type text}, {"State", type text}, {"Store ID", Int64.Type}
    }),
    StoreLoc_Trim = Table.TransformColumns(StoreLoc_Typed, {{"State", Text.Trim, type text}}),
    StoreLoc_FixNY = Table.ReplaceValue(StoreLoc_Trim, "NY", "New York", Replacer.ReplaceValue, {"State"}),
    StoreLoc_FixCT = Table.ReplaceValue(StoreLoc_FixNY, "CT", "Connecticut", Replacer.ReplaceValue, {"State"}),
    StoreLoc_East = Table.SelectRows(StoreLoc_FixCT, each [State] = "New York" or [State] = "Connecticut"),

    // =========================================================================
    // PART 1: Store Sales (Jan 1, 2022 – Dec 31, 2025)
    // =========================================================================
    StoreSales_Sheet = Source{[Item="Store Sales", Kind="Sheet"]}[Data],
    StoreHeaders = Table.PromoteHeaders(StoreSales_Sheet, [PromoteAllScalars=true]),
    StoreDropDirtyCat = Table.RemoveColumns(StoreHeaders, {"Category"}),
    StoreTyped = Table.TransformColumnTypes(StoreDropDirtyCat, {
        {"Transaction Date", type date},
        {"Store ID", Int64.Type},
        {"Prod Num", type text},
        {"Sale Amount", Currency.Type}
    }),
    StoreTrimProd = Table.TransformColumns(StoreTyped, {{"Prod Num", Text.Trim, type text}}),
    StoreJoinEast = Table.NestedJoin(StoreTrimProd, {"Store ID"}, StoreLoc_East, {"Store ID"}, "StoreInfo", JoinKind.Inner),
    StoreExpandState = Table.ExpandTableColumn(StoreJoinEast, "StoreInfo", {"State"}, {"State"}),
    StoreAddChannel = Table.AddColumn(StoreExpandState, "Sales Channel", each "In-Store", type text),
    StoreReady = Table.SelectColumns(StoreAddChannel, {
        "Transaction Date", "Store ID", "State", "Prod Num", "Sale Amount", "Sales Channel"
    }),

    // =========================================================================
    // PART 2: Online Sales (Jan 1, 2022 – Nov 30, 2025)
    // =========================================================================
    OnlineSales_Sheet = Source{[Item="Online Sales", Kind="Sheet"]}[Data],
    OnlineHeaders = Table.PromoteHeaders(OnlineSales_Sheet, [PromoteAllScalars=true]),
    OnlineTrimText = Table.TransformColumns(OnlineHeaders, {
        {"Prod Num", each Text.Trim(Text.From(_)), type text},
        {"Ship-to State", each Text.Trim(Text.From(_)), type text}
    }),
    OnlineFixNY = Table.ReplaceValue(OnlineTrimText, "NY", "New York", Replacer.ReplaceValue, {"Ship-to State"}),
    OnlineFixCT = Table.ReplaceValue(OnlineFixNY, "CT", "Connecticut", Replacer.ReplaceValue, {"Ship-to State"}),
    OnlineEastOnly = Table.SelectRows(OnlineFixCT, each [#"Ship-to State"] = "New York" or [#"Ship-to State"] = "Connecticut"),
    OnlineAddDate = Table.AddColumn(
        OnlineEastOnly,
        "Transaction Date",
        each #date(
            Int64.From(Text.Trim(Text.From([Year]))),
            Int64.From(Text.Trim(Text.From([Month]))),
            Int64.From(Text.Trim(Text.From([Day])))
        ),
        type date
    ),
    OnlineRename = Table.RenameColumns(OnlineAddDate, {
        {"Sales Total", "Sale Amount"},
        {"Ship-to State", "State"}
    }),
    OnlineAddStoreID = Table.AddColumn(OnlineRename, "Store ID", each null, Int64.Type),
    OnlineAddChannel = Table.AddColumn(OnlineAddStoreID, "Sales Channel", each "Online", type text),
    OnlineReady = Table.SelectColumns(OnlineAddChannel, {
        "Transaction Date", "Store ID", "State", "Prod Num", "Sale Amount", "Sales Channel"
    }),

    // =========================================================================
    // PART 3: Combine In-Store + Online Sales into One Unified Fact Table
    // =========================================================================
    CombinedSales = Table.Combine({StoreReady, OnlineReady}),
    FinalTypes = Table.TransformColumnTypes(CombinedSales, {
        {"Transaction Date", type date},
        {"Store ID", Int64.Type},
        {"State", type text},
        {"Prod Num", type text},
        {"Sale Amount", Currency.Type},
        {"Sales Channel", type text}
    })
in
    FinalTypes
