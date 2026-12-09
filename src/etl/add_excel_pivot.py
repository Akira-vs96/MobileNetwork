# -*- coding: utf-8 -*-
"""
Добавляет лист Pivot_Table_Analysis в data/processed/master_mobile_internet_2006_2026.xlsx
через Excel COM (win32com.client):
  - PivotTable 1: Region x Period (Сумма трафика ПБ, Средний трафик ГБ/мес) + Фильтр Is_CIS
  - PivotTable 2: Consumption_Tier x Dominant_Network (Количество наблюдений)
  - PivotChart: столбчатая диаграмма по PivotTable 1
"""
from pathlib import Path
import time
import win32com.client as win32

ROOT = Path(__file__).resolve().parents[2]
XLSX = str(ROOT / "data" / "processed" / "master_mobile_internet_2006_2026.xlsx")


def main():
    excel = win32.Dispatch("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False

    # Находим уже открытую книгу или открываем заново
    wb = None
    for b in excel.Workbooks:
        if "master_mobile_internet_2006_2026" in b.Name:
            wb = b
            break
    if wb is None:
        wb = excel.Workbooks.Open(XLSX)

    # Удаляем старый лист Pivot_Table_Analysis если есть
    for sh in list(wb.Worksheets):
        if sh.Name == "Pivot_Table_Analysis":
            sh.Delete()

    ws_data = wb.Worksheets("Clean_Master_Data")
    last_row = ws_data.Cells(ws_data.Rows.Count, 1).End(-4162).Row  # xlUp
    last_col = ws_data.Cells(1, ws_data.Columns.Count).End(-4159).Column  # xlToLeft
    src_range = ws_data.Range(ws_data.Cells(1, 1), ws_data.Cells(last_row, last_col))

    ws_piv = wb.Worksheets.Add(After=wb.Worksheets("Excel_Formulas_Stats"))
    ws_piv.Name = "Pivot_Table_Analysis"
    ws_piv.Cells(1, 1).Value = "Сводный анализ (Pivot Table & Pivot Chart): мобильный интернет-трафик 2006–2026"
    ws_piv.Cells(1, 1).Font.Bold = True
    ws_piv.Cells(1, 1).Font.Size = 13

    # PivotCache (xlDatabase = 1)
    pcache = wb.PivotCaches().Create(SourceType=1, SourceData=src_range)

    # PivotTable 1: Region x Period
    pt1 = pcache.CreatePivotTable(TableDestination=ws_piv.Cells(4, 1), TableName="ptRegionPeriod")
    pt1.PivotFields("Is_CIS").Orientation = 3           # xlPageField
    pt1.PivotFields("Region").Orientation = 1           # xlRowField
    pt1.PivotFields("Period").Orientation = 2           # xlColumnField

    df1 = pt1.AddDataField(pt1.PivotFields("Mobile_Data_Traffic_PB"), "Сумма трафика (ПБ)", -4157)  # xlSum
    df1.NumberFormat = "#,##0.0"

    # PivotTable 2: Consumption_Tier x Dominant_Network (ниже, чтобы не пересекаться с pt1)
    pt2 = pcache.CreatePivotTable(TableDestination=ws_piv.Cells(18, 1), TableName="ptTierNetwork")
    pt2.PivotFields("Consumption_Tier").Orientation = 1  # xlRowField
    pt2.PivotFields("Dominant_Network").Orientation = 2  # xlColumnField
    df3 = pt2.AddDataField(pt2.PivotFields("Key"), "Кол-во страно-лет", -4112)  # xlCount
    df3.NumberFormat = "#,##0"

    # PivotChart для pt1 (справа от таблиц)
    shape = ws_piv.Shapes.AddChart2(201, 51, 540, 45, 540, 320)  # xlColumnClustered = 51
    chart = shape.Chart
    chart.SetSourceData(pt1.TableRange2)
    chart.HasTitle = True
    chart.ChartTitle.Text = "Мобильный трафик (ПБ) по регионам и периодам 2006–2026"

    ws_piv.Columns.AutoFit()
    ws_piv.Activate()
    wb.Save()
    time.sleep(1)
    print(f"Pivot_Table_Analysis added & saved to {XLSX} (rows={last_row}, cols={last_col})")


if __name__ == "__main__":
    main()
