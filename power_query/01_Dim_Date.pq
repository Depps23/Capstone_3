// Query Name: Dim_Date
// Upgraded from M_DateTableExpression.txt for EmporiUm (2022–2025)
// After loading into Power BI:
//   1. Right-click Dim_Date -> "Mark as date table" -> select [Date]
//   2. Select [Month of year] -> Sort by column -> [Month of Year Number]
//   3. Select [Period] -> Sort by column -> [CalendarMonth]
//   4. Select [Day of week] -> Sort by column -> [Day of Week number]

let
    StartDate = #date(2022, 1, 1),
    EndDate = #date(2025, 12, 31),
    // +1 ensures EndDate (Dec 31, 2025) is included
    NumberOfDays = Duration.Days(Duration.From(EndDate - StartDate)) + 1,
    Source = List.Dates(StartDate, NumberOfDays, #duration(1, 0, 0, 0)),
    TableFromList = Table.FromList(Source, Splitter.SplitByNothing(), {"Date"}),
    ChangeType = Table.TransformColumnTypes(TableFromList, {{"Date", type date}}),
    Year = Table.AddColumn(ChangeType, "Year", each Date.Year([Date]), Int64.Type),
    Quarter = Table.AddColumn(Year, "Quarter", each "Q" & Number.ToText(Date.QuarterOfYear([Date])), type text),
    MonthOfYearNumber = Table.AddColumn(Quarter, "Month of Year Number", each Date.Month([Date]), Int64.Type),
    MonthOfYearName = Table.AddColumn(MonthOfYearNumber, "Month of year", each Date.ToText([Date], "MMMM"), type text),
    DayOfMonth = Table.AddColumn(MonthOfYearName, "Day of Month", each Date.Day([Date]), Int64.Type),
    DayOfWeekNumber = Table.AddColumn(DayOfMonth, "Day of Week number", each Date.DayOfWeek([Date]), Int64.Type),
    DayOfWeekName = Table.AddColumn(DayOfWeekNumber, "Day of week", each Date.ToText([Date], "dddd"), type text),
    PeriodNumber = Table.AddColumn(DayOfWeekName, "CalendarMonth", each Int64.From(Date.ToText([Date], "yyyyMM")), Int64.Type),
    Period = Table.AddColumn(PeriodNumber, "Period", each Date.ToText([Date], "MMM") & "-" & Date.ToText([Date], "yy"), type text)
in
    Period
