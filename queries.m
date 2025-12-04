// =================================================
// Power Query M Code for DotDesignPop Asset Intelligence Dashboard
// Generated: 2025-12-04 01:31:24
// =================================================


// === Date_Dimension ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Date_Dimension_Sheet = Source{[Item="Date_Dimension",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Date_Dimension_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Geography ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Geography_Sheet = Source{[Item="Geography",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Geography_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === SKU_Master ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    SKU_Master_Sheet = Source{[Item="SKU_Master",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(SKU_Master_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Clients ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Clients_Sheet = Source{[Item="Clients",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Clients_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Inventory ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Inventory_Sheet = Source{[Item="Inventory",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Inventory_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Shipments ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Shipments_Sheet = Source{[Item="Shipments",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Shipments_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Service_Records ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Service_Records_Sheet = Source{[Item="Service_Records",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Service_Records_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Jobs ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Jobs_Sheet = Source{[Item="Jobs",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Jobs_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Budget_Targets ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Budget_Targets_Sheet = Source{[Item="Budget_Targets",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Budget_Targets_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Sales_Transactions ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Sales_Transactions_Sheet = Source{[Item="Sales_Transactions",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Sales_Transactions_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === Performance_Over_Time ===

let
    Source = Excel.Workbook(File.Contents("[Source File Path]"), null, true),
    Performance_Over_Time_Sheet = Source{[Item="Performance_Over_Time",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Performance_Over_Time_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers", {})
in
    #"Changed Type"


// === DateTable ===

let
    StartDate = #date(2020, 1, 1),
    EndDate = #date(2030, 12, 31),
    NumberOfDays = Duration.Days(EndDate - StartDate) + 1,
    DateList = List.Dates(StartDate, NumberOfDays, #duration(1, 0, 0, 0)),
    #"Converted to Table" = Table.FromList(DateList, Splitter.SplitByNothing(), {"Date"}, null, ExtraValues.Error),
    #"Changed Type" = Table.TransformColumnTypes(#"Converted to Table", {"Date", type date}),
    #"Added Year" = Table.AddColumn(#"Changed Type", "Year", each Date.Year([Date]), Int64.Type),
    #"Added Month" = Table.AddColumn(#"Added Year", "Month", each Date.Month([Date]), Int64.Type),
    #"Added Month Name" = Table.AddColumn(#"Added Month", "Month Name", each Date.MonthName([Date]), type text),
    #"Added Quarter" = Table.AddColumn(#"Added Month Name", "Quarter", each "Q" & Text.From(Date.QuarterOfYear([Date])), type text),
    #"Added Day" = Table.AddColumn(#"Added Quarter", "Day", each Date.Day([Date]), Int64.Type),
    #"Added Day Name" = Table.AddColumn(#"Added Day", "Day Name", each Date.DayOfWeekName([Date]), type text),
    #"Added Week Number" = Table.AddColumn(#"Added Day Name", "Week Number", each Date.WeekOfYear([Date]), Int64.Type),
    #"Added Is Weekend" = Table.AddColumn(#"Added Week Number", "Is Weekend", each Date.DayOfWeek([Date]) >= 5, type logical),
    #"Added Year-Month" = Table.AddColumn(#"Added Is Weekend", "Year-Month", each Text.From([Year]) & "-" & Text.PadStart(Text.From([Month]), 2, "0"), type text)
in
    #"Added Year-Month"
