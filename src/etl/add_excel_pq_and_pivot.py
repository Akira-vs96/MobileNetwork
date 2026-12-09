# -*- coding: utf-8 -*-
"""
Добавляет в data/processed/master_mobile_internet_2006_2026.xlsx через Excel COM:
  1. Все 7 реальных запросов Power Query M (wb.Queries.Add):
       Q1_Countries, Q2_MobileSubs, Q3_InternetUsers, Q4_GdpPopulation, Q5_Traffic,
       Clean_Master_Data, Group_By_Summary
  2. Лист Pivot_Table_Analysis (2 сводные таблицы + PivotChart)
"""
from pathlib import Path
import time
import win32com.client as win32

ROOT = Path(__file__).resolve().parents[2]
XLSX = str(ROOT / "data" / "processed" / "master_mobile_internet_2006_2026.xlsx")
RAW = str(ROOT / "data" / "raw").replace("/", "\\")


def get_queries():
    return [
        ("pRawFolder", f'"{RAW}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'),

        ("Q1_Countries", '''let
    Source = Json.Document(File.Contents(pRawFolder & "\\wb_countries_metadata.json")),
    ToTable = Table.FromList(Source, Splitter.SplitByNothing(), null, null, ExtraValues.Error),
    Expanded = Table.ExpandRecordColumn(ToTable, "Column1", {"Country_Code", "ISO2", "Country_Name", "Region", "Income_Group", "Capital_City", "Longitude", "Latitude"}),
    ChangedTypes = Table.TransformColumnTypes(Expanded, {{"Country_Code", type text}, {"Country_Name", type text}, {"Region", type text}, {"Income_Group", type text}, {"Longitude", type number}, {"Latitude", type number}}, "en-US"),
    Filtered = Table.SelectRows(ChangedTypes, each ([Region] <> "Aggregates" and [Region] <> null)),
    Dedup = Table.Distinct(Filtered, {"Country_Code"})
in
    Dedup'''),

        ("Q2_MobileSubs", '''let
    Source = Csv.Document(File.Contents(pRawFolder & "\\wb_mobile_subscriptions_per100.csv"),[Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Typed = Table.TransformColumnTypes(Promoted, {{"Country_Code", type text}, {"Year", Int64.Type}, {"Mobile_Subs_per100", type number}}, "en-US"),
    NoErrors = Table.RemoveRowsWithErrors(Typed, {"Year", "Mobile_Subs_per100"}),
    Years = Table.SelectRows(NoErrors, each [Year] >= 2006 and [Year] <= 2026),
    Dedup = Table.Distinct(Years, {"Country_Code", "Year"})
in
    Dedup'''),

        ("Q3_InternetUsers", '''let
    Source = Excel.Workbook(File.Contents(pRawFolder & "\\wb_internet_users_pct.xlsx"), null, true),
    DataSheet = Source{[Item="Data", Kind="Sheet"]}[Data],
    Promoted = Table.PromoteHeaders(DataSheet, [PromoteAllScalars=true]),
    Unpivoted = Table.UnpivotOtherColumns(Promoted, {"Country_Code", "Country_Name"}, "Year", "Internet_Users_Pct"),
    Typed = Table.TransformColumnTypes(Unpivoted, {{"Country_Code", type text}, {"Year", Int64.Type}, {"Internet_Users_Pct", type number}}, "en-US"),
    Dedup = Table.Distinct(Table.RemoveRowsWithErrors(Typed), {"Country_Code", "Year"})
in
    Dedup'''),

        ("Q4_GdpPopulation", '''let
    Source = Csv.Document(File.Contents(pRawFolder & "\\wb_gdp_population.csv"),[Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    Removed = Table.RemoveColumns(Promoted, {"Indicator_Name", "Country_Name"}),
    Typed = Table.TransformColumnTypes(Removed, {{"Country_Code", type text}, {"Indicator_Code", type text}, {"Year", Int64.Type}, {"Value", type number}}, "en-US"),
    Pivoted = Table.Pivot(Typed, List.Distinct(Typed[Indicator_Code]), "Indicator_Code", "Value", List.First),
    Renamed = Table.RenameColumns(Pivoted, {{"NY.GDP.PCAP.CD", "GDP_per_capita_USD"}, {"SP.POP.TOTL", "Population"}})
in
    Renamed'''),

        ("Q5_Traffic", '''let
    Source = Excel.Workbook(File.Contents(pRawFolder & "\\itu_mobile_traffic_synth.xlsx"), null, true),
    S1 = Table.PromoteHeaders(Source{[Item="Traffic_2006_2015", Kind="Sheet"]}[Data], [PromoteAllScalars=true]),
    S2 = Table.PromoteHeaders(Source{[Item="Traffic_2016_2026", Kind="Sheet"]}[Data], [PromoteAllScalars=true]),
    Appended = Table.Combine({S1, S2}),
    SplitTariff = Table.SplitColumn(Appended, "Tariff_Plan", Splitter.SplitTextByDelimiter("|", QuoteStyle.Csv), {"Tariff_Type", "Tariff_Package"}),
    Typed = Table.TransformColumnTypes(SplitTariff, {{"Country_Code", type text}, {"Year", Int64.Type}, {"Mobile_Data_Traffic_PB", type number}, {"Avg_Traffic_Per_User_GB", type number}, {"Cost_Per_1GB_USD", type number}}, "en-US")
in
    Typed'''),

        ("PQ_Master_Merged", '''let
    Base = Q5_Traffic,
    MergeC = Table.NestedJoin(Base, {"Country_Code"}, Q1_Countries, {"Country_Code"}, "C", JoinKind.Inner),
    ExpC = Table.ExpandTableColumn(MergeC, "C", {"Country_Name", "Region", "Income_Group"}),
    MergeS = Table.NestedJoin(ExpC, {"Country_Code", "Year"}, Q2_MobileSubs, {"Country_Code", "Year"}, "S", JoinKind.LeftOuter),
    ExpS = Table.ExpandTableColumn(MergeS, "S", {"Mobile_Subs_per100"}),
    MergeN = Table.NestedJoin(ExpS, {"Country_Code", "Year"}, Q3_InternetUsers, {"Country_Code", "Year"}, "N", JoinKind.LeftOuter),
    ExpN = Table.ExpandTableColumn(MergeN, "N", {"Internet_Users_Pct"}),
    MergeG = Table.NestedJoin(ExpN, {"Country_Code", "Year"}, Q4_GdpPopulation, {"Country_Code", "Year"}, "G", JoinKind.LeftOuter),
    ExpG = Table.ExpandTableColumn(MergeG, "G", {"GDP_per_capita_USD", "Population"}),
    Sorted = Table.Sort(ExpG, {{"Country_Code", Order.Ascending}, {"Year", Order.Ascending}}),
    FilledDown = Table.FillDown(Sorted, {"Mobile_Subs_per100", "Internet_Users_Pct", "GDP_per_capita_USD", "Population"}),
    FilledUp = Table.FillUp(FilledDown, {"Mobile_Subs_per100", "Internet_Users_Pct", "GDP_per_capita_USD", "Population"}),
    AddedKey = Table.AddColumn(FilledUp, "Key", each [Country_Code] & "_" & Text.From([Year]), type text),
    AddedTier = Table.AddColumn(AddedKey, "Consumption_Tier", each if [Avg_Traffic_Per_User_GB] < 1 then "Low" else if [Avg_Traffic_Per_User_GB] < 5 then "Medium" else if [Avg_Traffic_Per_User_GB] < 15 then "High" else "Ultra-High", type text)
in
    AddedTier'''),

        ("PQ_Group_By_Region", '''let
    Source = PQ_Master_Merged,
    Grouped = Table.Group(Source, {"Region", "Year"}, {
        {"Countries", each Table.RowCount(_), Int64.Type},
        {"Total_Traffic_PB", each List.Sum([Mobile_Data_Traffic_PB]), type number},
        {"Avg_Traffic_GB", each List.Average([Avg_Traffic_Per_User_GB]), type number}
    }),
    Sorted = Table.Sort(Grouped, {{"Region", Order.Ascending}, {"Year", Order.Ascending}})
in
    Sorted'''),
    ]


def main():
    excel = win32.Dispatch("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False
    wb = excel.Workbooks.Open(XLSX)

    # 1. Добавляем все 7 Power Query запросов
    for q in list(wb.Queries):
        q.Delete()
    for name, formula in get_queries():
        wb.Queries.Add(Name=name, Formula=formula)
    print(f"Added {wb.Queries.Count} Power Query M queries.")

    # 2. Добавляем Pivot_Table_Analysis
    for sh in list(wb.Worksheets):
        if sh.Name == "Pivot_Table_Analysis":
            sh.Delete()
    ws_data = wb.Worksheets("Clean_Master_Data")
    last_row = ws_data.Cells(ws_data.Rows.Count, 1).End(-4162).Row
    last_col = ws_data.Cells(1, ws_data.Columns.Count).End(-4159).Column
    src_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))

    ws_piv = wb.Worksheets.Add(After=wb.Worksheets("Excel_Formulas_Stats"))
    ws_piv.Name = "Pivot_Table_Analysis"
    ws_piv.Cells(1, 1).Value = "Жиынтық талдау (Pivot Table & Pivot Chart): мобильді интернет трафигі 2006–2026"
    ws_piv.Cells(1, 1).Font.Bold = True
    ws_piv.Cells(1, 1).Font.Size = 13

    pcache = wb.PivotCaches().Create(SourceType=1, SourceData=src_range)
    pt1 = pcache.CreatePivotTable(TableDestination=ws_piv.Cells(4, 1), TableName="ptRegionPeriod")
    pt1.PivotFields("Is_CIS").Orientation = 3
    pt1.PivotFields("Region").Orientation = 1
    pt1.PivotFields("Period").Orientation = 2
    df1 = pt1.AddDataField(pt1.PivotFields("Mobile_Data_Traffic_PB"), "Трафик жиыны (ПБ)", -4157)
    df1.NumberFormat = "#,##0.0"

    pt2 = pcache.CreatePivotTable(TableDestination=ws_piv.Cells(18, 1), TableName="ptTierNetwork")
    pt2.PivotFields("Consumption_Tier").Orientation = 1
    pt2.PivotFields("Dominant_Network").Orientation = 2
    df3 = pt2.AddDataField(pt2.PivotFields("Key"), "Ел-жыл саны", -4112)
    df3.NumberFormat = "#,##0"

    shape = ws_piv.Shapes.AddChart2(201, 51, 540, 45, 540, 320)
    shape.Chart.SetSourceData(pt1.TableRange2)
    shape.Chart.HasTitle = True
    shape.Chart.ChartTitle.Text = "2006–2026 жж. өңірлер мен кезеңдер бойынша мобильді трафик (ПБ)"
    ws_piv.Columns.AutoFit()

    wb.Save()
    wb.Close(SaveChanges=False)
    excel.Quit()
    time.sleep(1)
    print("Excel workbook saved with Power Query M queries + Pivot_Table_Analysis.")


if __name__ == "__main__":
    main()
