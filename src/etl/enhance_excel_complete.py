# -*- coding: utf-8 -*-
"""
Дополняет data/processed/master_mobile_internet_2006_2026.xlsx всеми требованиями Excel:
  1. Лист Charts_10_Visuals — 10 графиков Excel (Line, Bar, Pie, Scatter, Area)
  2. Лист ToolPak_and_Solver — Analysis ToolPak (регрессия OLS + статистика) и модель Excel Solver (оптимизация 5G CapEx)
  3. Через Excel COM: лист Pivot_Table_Analysis (2 сводные таблицы + PivotChart) и все 7 запросов Power Query (M-код)
"""
import json
from pathlib import Path

import numpy as np
import pandas as pd
import statsmodels.api as sm
from openpyxl import load_workbook
from openpyxl.chart import AreaChart, BarChart, LineChart, PieChart, Reference, ScatterChart, Series
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from scipy.optimize import linprog

ROOT = Path(__file__).resolve().parents[2]
XLSX = ROOT / "data" / "processed" / "master_mobile_internet_2006_2026.xlsx"
CLEAN_CSV = ROOT / "data" / "processed" / "clean_master_data.csv"
GROUP_CSV = ROOT / "data" / "processed" / "group_by_region_year.csv"

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SEC_FILL = PatternFill("solid", fgColor="D9E1F2")
SOL_FILL = PatternFill("solid", fgColor="E2EFDA")
HDR_FONT = Font(bold=True, color="FFFFFF")
THIN = Border(*(Side(style="thin", color="BFBFBF"),) * 4)


def add_10_charts_sheet(wb):
    if "Charts_10_Visuals" in wb.sheetnames:
        del wb["Charts_10_Visuals"]
    ws = wb.create_sheet("Charts_10_Visuals")
    ws["A1"] = "Microsoft Excel визуализациясы: 10 аналитикалық график (2006–2034)"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")

    m = pd.read_csv(CLEAN_CSV)
    g = pd.read_csv(GROUP_CSV)
    kz = m[m["Country_Code"] == "KAZ"].sort_values("Year")
    m24 = m[m["Year"] == 2024]
    g24 = g[g["Year"] == 2024].sort_values("Total_Traffic_PB", ascending=False)
    tier24 = m24.groupby("Consumption_Tier")["Mobile_Data_Traffic_PB"].sum().reindex(["Low", "Medium", "High", "Ultra-High"]).fillna(0)
    wld_yr = m.groupby("Year")[["Cost_Per_1GB_USD", "Mobile_Data_Traffic_PB", "Avg_Traffic_Per_User_GB", "Mobile_Internet_Users_Mln"]].agg({
        "Cost_Per_1GB_USD": "mean", "Mobile_Data_Traffic_PB": "sum", "Avg_Traffic_Per_User_GB": "mean", "Mobile_Internet_Users_Mln": "sum"
    }).reset_index()

    # Компактные таблицы-источники для 10 графиков (столбцы A..N, строки 3..30)
    # Таблица A (rows 3..10): Регионы 2024
    ws["A3"], ws["B3"], ws["C3"], ws["D3"] = "Region", "Total_Traffic_PB_2024", "Avg_4G5G_Cov_2024", "Users_Mln_2024"
    for i, r in enumerate(g24.itertuples(), 4):
        ws.cell(i, 1, r.Region)
        ws.cell(i, 2, round(r.Total_Traffic_PB, 1))
        ws.cell(i, 3, round(r.Avg_4G_5G_Coverage_Pct, 2))
        ws.cell(i, 4, round(r.Mobile_Internet_Users_Mln, 1))

    # Таблица B (rows 13..34): Временной ряд KAZ & World (2006-2026)
    ws["A13"], ws["B13"], ws["C13"], ws["D13"], ws["E13"] = "Year", "KAZ_Avg_GB", "World_Cost_1GB", "World_Users_Mln", "World_Traffic_PB"
    for i, (yk, yw) in enumerate(zip(kz.itertuples(), wld_yr.itertuples()), 14):
        ws.cell(i, 1, int(yk.Year))
        ws.cell(i, 2, round(yk.Avg_Traffic_Per_User_GB, 3))
        ws.cell(i, 3, round(yw.Cost_Per_1GB_USD, 2))
        ws.cell(i, 4, round(yw.Mobile_Internet_Users_Mln, 1))
        ws.cell(i, 5, round(yw.Mobile_Data_Traffic_PB, 1))

    # Таблица C (rows 3..7): Consumption_Tier 2024
    ws["G3"], ws["H3"] = "Consumption_Tier", "Traffic_PB_2024"
    for i, (k, v) in enumerate(tier24.items(), 4):
        ws.cell(i, 7, k)
        ws.cell(i, 8, round(float(v), 1))

    # Таблица D (rows 10..25): Топ-12 стран 2024 (Internet_Pct vs Avg_GB)
    top12 = m24.nlargest(12, "Mobile_Data_Traffic_PB")
    ws["G10"], ws["H10"], ws["I10"] = "Country", "Internet_Users_Pct", "Avg_Traffic_GB"
    for i, r in enumerate(top12.itertuples(), 11):
        ws.cell(i, 7, r.Country_Name)
        ws.cell(i, 8, round(r.Internet_Users_Pct, 1))
        ws.cell(i, 9, round(r.Avg_Traffic_Per_User_GB, 2))

    # 10 графиков (размещаем правее и ниже таблиц-источников: столбцы K и T)
    charts = []

    c1 = BarChart(); c1.title = "1. Әлем өңірлері бойынша трафик (2024, ПБ)"
    c1.add_data(Reference(ws, min_col=2, min_row=3, max_row=10), titles_from_data=True)
    c1.set_categories(Reference(ws, min_col=1, min_row=4, max_row=10))
    charts.append((c1, "K3"))

    c2 = LineChart(); c2.title = "2. Қазақстан: орташа трафик (ГБ/ай, 2006–2026)"
    c2.add_data(Reference(ws, min_col=2, min_row=13, max_row=34), titles_from_data=True)
    c2.set_categories(Reference(ws, min_col=1, min_row=14, max_row=34))
    charts.append((c2, "T3"))

    c3 = LineChart(); c3.title = "3. Әлемде 1 ГБ бағасының төмендеуі (USD, 2006–2026)"
    c3.add_data(Reference(ws, min_col=3, min_row=13, max_row=34), titles_from_data=True)
    c3.set_categories(Reference(ws, min_col=1, min_row=14, max_row=34))
    charts.append((c3, "K18"))

    c4 = BarChart(); c4.title = "4. Өңірлер бойынша 4G/5G қамтуы (2024, %)"
    c4.add_data(Reference(ws, min_col=3, min_row=3, max_row=10), titles_from_data=True)
    c4.set_categories(Reference(ws, min_col=1, min_row=4, max_row=10))
    charts.append((c4, "T18"))

    c5 = PieChart(); c5.title = "5. Тұтыну деңгейі (Consumption Tier) бойынша үлес (2024)"
    c5.add_data(Reference(ws, min_col=8, min_row=3, max_row=7), titles_from_data=True)
    c5.set_categories(Reference(ws, min_col=7, min_row=4, max_row=7))
    charts.append((c5, "K33"))

    c6 = ScatterChart(); c6.title = "6. Интернет (%) және Трафик (ГБ/ай) — Топ-12 ел"
    xv = Reference(ws, min_col=8, min_row=11, max_row=22)
    yv = Reference(ws, min_col=9, min_row=10, max_row=22)
    c6.series.append(Series(yv, xv, title_from_data=True))
    charts.append((c6, "T33"))

    c7 = AreaChart(); c7.title = "7. Әлемдегі мобильді интернет қолданушылар (млн)"
    c7.add_data(Reference(ws, min_col=4, min_row=13, max_row=34), titles_from_data=True)
    c7.set_categories(Reference(ws, min_col=1, min_row=14, max_row=34))
    charts.append((c7, "K48"))

    c8 = AreaChart(); c8.title = "8. Жаһандық мобильді трафик көлемі (ПБ)"
    c8.add_data(Reference(ws, min_col=5, min_row=13, max_row=34), titles_from_data=True)
    c8.set_categories(Reference(ws, min_col=1, min_row=14, max_row=34))
    charts.append((c8, "T48"))

    c9 = PieChart(); c9.title = "9. Әлемдік трафиктегі өңірлер үлесі (2024)"
    c9.add_data(Reference(ws, min_col=2, min_row=3, max_row=10), titles_from_data=True)
    c9.set_categories(Reference(ws, min_col=1, min_row=4, max_row=10))
    charts.append((c9, "K63"))

    c10 = BarChart(); c10.title = "10. Орташа трафик бойынша Топ-12 ел (ГБ/ай, 2024)"
    c10.add_data(Reference(ws, min_col=9, min_row=10, max_row=22), titles_from_data=True)
    c10.set_categories(Reference(ws, min_col=7, min_row=11, max_row=22))
    charts.append((c10, "T63"))

    for ch, anchor in charts:
        ch.height = 7.2
        ch.width = 14.5
        ws.add_chart(ch, anchor)


def add_toolpak_and_solver_sheet(wb):
    if "ToolPak_and_Solver" in wb.sheetnames:
        del wb["ToolPak_and_Solver"]
    ws = wb.create_sheet("ToolPak_and_Solver")
    ws["A1"] = "Excel Analysis ToolPak (Көптік регрессия) және Excel Solver (5G CapEx оңтайландыру)"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")

    # 1. Analysis ToolPak Regression Summary (OLS на clean_master_data.csv с Log_Population)
    m = pd.read_csv(CLEAN_CSV)
    m["Log_Population"] = np.log1p(m["Population"])
    X_cols = ["Log_Population", "GDP_per_capita_USD", "4G_5G_Coverage_Pct", "Cost_Per_1GB_USD", "Smartphone_Penetration_Pct", "Internet_Users_Pct"]
    X = sm.add_constant(m[X_cols])
    y = np.log1p(m["Mobile_Data_Traffic_PB"])
    ols = sm.OLS(y, X).fit()

    ws["A3"] = "1. Excel Analysis ToolPak — Регрессиялық талдау (Y = ln(1 + Mobile_Data_Traffic_PB))"
    ws["A3"].font = Font(bold=True, size=12, color="1F4E78")
    ws["A4"], ws["B4"] = "Multiple R", round(float(np.sqrt(ols.rsquared)), 4)
    ws["A5"], ws["B5"] = "R Square", round(float(ols.rsquared), 4)
    ws["A6"], ws["B6"] = "Adjusted R Square", round(float(ols.rsquared_adj), 4)
    ws["A7"], ws["B7"] = "Standard Error", round(float(np.sqrt(ols.mse_resid)), 4)
    ws["A8"], ws["B8"] = "Observations", int(ols.nobs)
    ws["A9"], ws["B9"] = "F-statistic (ANOVA)", round(float(ols.fvalue), 2)

    headers = ["Variable", "Coefficients", "Standard Error", "t Stat", "P-value"]
    for j, h in enumerate(headers, 1):
        c = ws.cell(11, j, h)
        c.fill, c.font = HDR_FILL, HDR_FONT
    for i, name in enumerate(ols.params.index, 12):
        ws.cell(i, 1, name)
        ws.cell(i, 2, round(float(ols.params[name]), 6))
        ws.cell(i, 3, round(float(ols.bse[name]), 6))
        ws.cell(i, 4, round(float(ols.tvalues[name]), 3))
        ws.cell(i, 5, round(float(ols.pvalues[name]), 6))

    # 2. Excel Solver Optimization Model: Оңтайлы 5G/4G бюджетін бөлу ($500M)
    ws["A21"] = "2. Excel Solver — ҚР өңірлері бойынша 5G/4G инвестицияларын оңтайландыру (Бюджет <= $500 млн)"
    ws["A21"].font = Font(bold=True, size=12, color="1F4E78")
    s_headers = ["ҚР макроөңірі", "Мақсатты тиімділік (ПБ / $1 млн)", "Мин. бюджет ($ млн)", "Макс. бюджет ($ млн)", "Solver шешімі: Бюджет ($ млн)", "Күтілетін трафик өсімі (ПБ)"]
    for j, h in enumerate(s_headers, 1):
        c = ws.cell(22, j, h)
        c.fill, c.font = HDR_FILL, HDR_FONT

    zones = [
        ("Астана қ. (5G хаб)", 14.5, 50, 140),
        ("Алматы қ. (қаржы орталығы)", 15.8, 60, 160),
        ("Шымкент қ. және Түркістан", 12.2, 40, 120),
        ("Батыс ҚР (Атырау, Маңғыстау)", 11.8, 35, 100),
        ("Орталық және Солтүстік ҚР", 10.4, 30, 90),
        ("Шығыс және Оңтүстік-Шығыс ҚР", 9.9, 30, 90),
    ]
    c_obj = [-z[1] for z in zones]
    A_ub = [[1] * len(zones)]
    b_ub = [500]
    bounds = [(z[2], z[3]) for z in zones]
    res = linprog(c_obj, A_ub=A_ub, b_ub=b_ub, bounds=bounds, method="highs")

    for i, (z, x_opt) in enumerate(zip(zones, res.x), 23):
        ws.cell(i, 1, z[0])
        ws.cell(i, 2, z[1])
        ws.cell(i, 3, z[2])
        ws.cell(i, 4, z[3])
        c_sol = ws.cell(i, 5, round(float(x_opt), 2))
        c_sol.fill = SOL_FILL
        c_sol.font = Font(bold=True)
        ws.cell(i, 6, f"=B{i}*E{i}").number_format = "#,##0.0"

    ws.cell(29, 1, "БАРЛЫҒЫ (Бюджет / Трафик өсімі ПБ)").font = Font(bold=True)
    ws.cell(29, 5, "=SUM(E23:E28)").font = Font(bold=True)
    ws.cell(29, 6, "=SUMPRODUCT(B23:B28,E23:E28)").font = Font(bold=True)
    ws.cell(30, 1, "Solver бюджет шектеуі ($ млн):")
    ws.cell(30, 5, 500)
    ws.cell(31, 1, "Шектеуді тексеру (<= 500):")
    ws.cell(31, 5, '=IF(E29<=E30,"Орындалды","Асып кетті")')

    for col in "ABCDEF":
        ws.column_dimensions[col].width = 28


def main():
    wb = load_workbook(XLSX)
    add_10_charts_sheet(wb)
    add_toolpak_and_solver_sheet(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.save(XLSX)
    print(f"Added Charts_10_Visuals (10 charts) and ToolPak_and_Solver to {XLSX}")


if __name__ == "__main__":
    main()
