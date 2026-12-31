// Query Name: Dim_Products
// Cleans Products (trims trailing spaces like "Apparel and Merchandise  "),
// parses book list.txt (UTF-8, strips numbering & outer asterisks, splits Title & Author),
// and joins using a normalized MatchKey so tricky titles match 100%:
//   - Mark Manson books ("Fck*" in Products vs "F*ck" in book list.txt)
//   - Curly vs straight apostrophes (e.g., "Sorcerer’s" vs "Sorcerer's")

let
    // 1. Load and clean Products sheet
    ExcelSource = Excel.Workbook(File.Contents("C:\Users\Deondre\Downloads\Capstone3_Sample_Sales.xlsx"), null, true),
    Products_Sheet = ExcelSource{[Item="Products", Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(Products_Sheet, [PromoteAllScalars=true]),
    TypedProducts = Table.TransformColumnTypes(PromotedHeaders, {
        {"Prod Num", type text},
        {"Product", type text},
        {"Category", type text},
        {"Subcategory", type text}
    }),
    TrimmedProducts = Table.TransformColumns(TypedProducts, {
        {"Prod Num", Text.Trim, type text},
        {"Product", Text.Trim, type text},
        {"Category", Text.Trim, type text},
        {"Subcategory", Text.Trim, type text}
    }),
    AddProdMatchKey = Table.AddColumn(
        TrimmedProducts,
        "MatchKey",
        each Text.Lower(Text.Trim(Text.Replace(Text.Replace([Product], "*", ""), "’", "'"))),
        type text
    ),

    // 2. Load and parse book list.txt (UTF-8 = 65001 preserves Brontë, Brené, etc.)
    BookLines = Lines.FromBinary(File.Contents("C:\Users\Deondre\Downloads\book list.txt"), null, null, 65001),
    BookTableRaw = Table.FromList(BookLines, Splitter.SplitByNothing(), {"RawLine"}),
    TrimRawLines = Table.TransformColumns(BookTableRaw, {{"RawLine", Text.Trim, type text}}),
    // Keep only book entry lines (drops "Bookstore stock list" header & blank lines)
    BookEntriesOnly = Table.SelectRows(TrimRawLines, each Text.Contains([RawLine], " by ")),
    AddCleanTitle = Table.AddColumn(
        BookEntriesOnly,
        "Book Title",
        each Text.Trim(
            Text.Trim(
                Text.AfterDelimiter(
                    Text.BeforeDelimiter([RawLine], " by ", {0, RelativePosition.FromEnd}),
                    ". "
                )
            ),
            "*"
        ),
        type text
    ),
    AddAuthor = Table.AddColumn(
        AddCleanTitle,
        "Author",
        each Text.Trim(Text.AfterDelimiter([RawLine], " by ", {0, RelativePosition.FromEnd})),
        type text
    ),
    AddBookMatchKey = Table.AddColumn(
        AddAuthor,
        "MatchKey",
        each Text.Lower(Text.Trim(Text.Replace(Text.Replace([Book Title], "*", ""), "’", "'"))),
        type text
    ),
    BookLookup = Table.Distinct(Table.SelectColumns(AddBookMatchKey, {"MatchKey", "Book Title", "Author"}), {"MatchKey"}),

    // 3. Left Outer Join Products with BookLookup
    MergedBooks = Table.NestedJoin(AddProdMatchKey, {"MatchKey"}, BookLookup, {"MatchKey"}, "BookInfo", JoinKind.LeftOuter),
    ExpandedBooks = Table.ExpandTableColumn(MergedBooks, "BookInfo", {"Book Title", "Author"}, {"Clean Book Title", "Author"}),

    // Use the clean book title where matched (fixes "Fck*" -> "F*ck")
    AddFinalProductName = Table.AddColumn(
        ExpandedBooks,
        "Display Name",
        each if [Clean Book Title] <> null then [Clean Book Title] else [Product],
        type text
    ),
    AddBookAndAuthor = Table.AddColumn(
        AddFinalProductName,
        "Title & Author",
        each if [Author] <> null then [Display Name] & " — " & [Author] else [Display Name],
        type text
    ),
    // Helpful boolean flag for the "Top-Selling Books (Excluding Textbooks)" visual
    AddIsGeneralBook = Table.AddColumn(
        AddBookAndAuthor,
        "Is Non-Textbook Book",
        each [Category] = "Books (General)",
        type logical
    ),
    FinalColumns = Table.SelectColumns(AddIsGeneralBook, {
        "Prod Num",
        "Display Name",
        "Author",
        "Title & Author",
        "Category",
        "Subcategory",
        "Is Non-Textbook Book"
    }),
    RenamedDisplayName = Table.RenameColumns(FinalColumns, {{"Display Name", "Product Name"}})
in
    RenamedDisplayName
