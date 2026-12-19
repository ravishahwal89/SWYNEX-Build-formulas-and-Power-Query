let
    // 1. Read the Excel table "tblData" from this workbook (Data tab -> From Table/Range creates this line)
    Source = Excel.CurrentWorkbook(){[Name="tblData"]}[Content],
    // 2. Set data types (record_id stays text)
    Typed = Table.TransformColumnTypes(Source, {{"record_id", type text}, {"date", type date}, {"team", type text}, {"target", Int64.Type}, {"actual", Int64.Type}, {"cost", Int64.Type}}),
    // 3. Trim team names so " Sales" and "Sales" are the same team
    Trimmed = Table.TransformColumns(Typed, {{"team", Text.Trim, type text}}),
    // 4. Group by team (same logic as SUMIFS / COUNTIFS)
    Grouped = Table.Group(Trimmed, {"team"}, {{"Records", each Table.RowCount(_), Int64.Type}, {"Total Target", each List.Sum([target]), Int64.Type}, {"Total Actual", each List.Sum([actual]), Int64.Type}, {"Total Cost", each List.Sum([cost]), Int64.Type}}),
    // 5. Variance = Actual - Target
    Variance = Table.AddColumn(Grouped, "Variance", each [Total Actual] - [Total Target], Int64.Type),
    // 6. Sort A-Z so the order matches SUMIFS_Summary
    Sorted = Table.Sort(Variance, {{"team", Order.Ascending}})
in
    Sorted
