# -*- coding: utf-8 -*-
"""
ЭТАП 2. Подготовка данных (Python-эквивалент шагов Power Query) и генерация
         data/processed/master_mobile_internet_2006_2026.xlsx

Каждый блок помечен ссылкой на соответствующий запрос/шаг из powerbi/power_query_steps.md:
  Q1 Countries   (Web/JSON)  -> фильтр агрегатов, Trim
  Q2 MobileSubs  (CSV)       -> типы, дубликаты, фильтр лет
  Q3 Internet    (Excel)     -> Unpivot Other Columns
  Q4 GdpPop      (CSV)       -> Pivot Column по Indicator_Code
  Q5 Traffic     (Excel x2)  -> Append Queries (2006–2015 + 2016–2026), Split Column (Tariff_Plan)
  Q6 Master      -> Merge Queries (Country_Code, Year), Fill Down/Up по стране, удаление null,
                    Merge Columns (Key, Country_Label), Conditional Column (Consumption_Tier)
  Q7 GroupBy     -> Group By Region + Year
"""
import json
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[2]
RAW = ROOT / "data" / "raw"
OUT = ROOT / "data" / "processed"
OUT.mkdir(parents=True, exist_ok=True)
MASTER = OUT / "master_mobile_internet_2006_2026.xlsx"
YEARS = list(range(2006, 2027))
CIS = ["KAZ", "RUS", "UZB", "KGZ", "TJK", "TKM", "AZE", "ARM", "BLR", "MDA", "UKR", "GEO"]


def dedup_types(df, value_cols):
    df = df.copy()
    df["Country_Code"] = df["Country_Code"].astype(str).str.strip().str.upper()
    df["Year"] = pd.to_numeric(df["Year"], errors="coerce")
    df = df.dropna(subset=["Year"])                       # Remove Errors
    df["Year"] = df["Year"].astype(int)
    for c in value_cols:
        df[c] = pd.to_numeric(df[c], errors="coerce")     # Change Type -> Decimal (ошибки -> null)
    df = df[df["Year"].between(2006, 2026)]
    return df.drop_duplicates(subset=["Country_Code", "Year"], keep="first")   # Remove Duplicates


def load_sources():
    # Q1 Countries (JSON)
    meta = pd.DataFrame(json.load(open(RAW / "wb_countries_metadata.json", encoding="utf-8")))
    for c in ["Country_Name", "Region", "Income_Group"]:
        meta[c] = meta[c].astype(str).str.strip()
    meta = meta[meta["Region"] != "Aggregates"].drop_duplicates("Country_Code")
    # Q2 MobileSubs (CSV)
    subs = dedup_types(pd.read_csv(RAW / "wb_mobile_subscriptions_per100.csv"), ["Mobile_Subs_per100"])
    # Q3 Internet (Excel wide -> Unpivot)
    w = pd.read_excel(RAW / "wb_internet_users_pct.xlsx", sheet_name="Data")
    net = w.melt(id_vars=["Country_Code", "Country_Name"], var_name="Year", value_name="Internet_Users_Pct")
    net = dedup_types(net, ["Internet_Users_Pct"])
    # Q4 GDP + Population (CSV stacked -> Pivot)
    gp = pd.read_csv(RAW / "wb_gdp_population.csv")
    gp = gp.pivot_table(index=["Country_Code", "Year"], columns="Indicator_Code", values="Value",
                        aggfunc="first", dropna=False).reset_index()
    gp = gp.rename(columns={"NY.GDP.PCAP.CD": "GDP_per_capita_USD", "SP.POP.TOTL": "Population"})
    gp = dedup_types(gp, ["GDP_per_capita_USD", "Population"])
    bb = dedup_types(pd.read_csv(RAW / "wb_fixed_broadband_per100.csv"), ["Fixed_Broadband_per100"])
    urb = dedup_types(pd.read_csv(RAW / "wb_urban_population_pct.csv"), ["Urban_Pop_Pct"])
    # Q5 Traffic (Excel: Append Queries двух листов)
    t1 = pd.read_excel(RAW / "itu_mobile_traffic_synth.xlsx", sheet_name="Traffic_2006_2015")
    t2 = pd.read_excel(RAW / "itu_mobile_traffic_synth.xlsx", sheet_name="Traffic_2016_2026")
    tr = pd.concat([t1, t2], ignore_index=True)
    num = [c for c in tr.columns if c not in ("Country_Code", "Dominant_Network", "Tariff_Plan", "Source_Note")]
    tr = dedup_types(tr, num)
    sp = tr["Tariff_Plan"].str.split("|", n=1, expand=True)               # Split Column by Delimiter
    tr["Tariff_Type"], tr["Tariff_Package"] = sp[0], sp[1]
    tr = tr.drop(columns=["Tariff_Plan", "Source_Note"])
    return meta, subs, net, gp, bb, urb, tr


def build_master():
    meta, subs, net, gp, bb, urb, tr = load_sources()
    # Q6 Merge Queries: Traffic (Inner) Countries, затем Left Outer остальные по (Country_Code, Year)
    m = tr.merge(meta[["Country_Code", "Country_Name", "Region", "Income_Group", "Capital_City",
                       "Latitude", "Longitude"]], on="Country_Code", how="inner")
    m = m.merge(subs[["Country_Code", "Year", "Mobile_Subs_per100"]], on=["Country_Code", "Year"], how="left")
    m = m.merge(net[["Country_Code", "Year", "Internet_Users_Pct"]], on=["Country_Code", "Year"], how="left")
    m = m.merge(gp[["Country_Code", "Year", "GDP_per_capita_USD", "Population"]], on=["Country_Code", "Year"], how="left")
    m = m.merge(bb[["Country_Code", "Year", "Fixed_Broadband_per100"]], on=["Country_Code", "Year"], how="left")
    m = m.merge(urb[["Country_Code", "Year", "Urban_Pop_Pct"]], on=["Country_Code", "Year"], how="left")

    wb_cols = ["Mobile_Subs_per100", "Internet_Users_Pct", "GDP_per_capita_USD", "Population",
               "Fixed_Broadband_per100", "Urban_Pop_Pct"]
    # Флаг качества (Conditional Column до заполнения): Observed / Filled
    m["WB_Data_Status"] = np.where(m[wb_cols[:4]].isna().any(axis=1), "Filled", "Observed")
    # Group by Country -> Fill Down -> Fill Up (Power Query: Table.FillDown / Table.FillUp)
    m = m.sort_values(["Country_Code", "Year"])
    m[wb_cols] = m.groupby("Country_Code")[wb_cols].transform(lambda s: s.ffill().bfill())
    # Remove rows with null in ключевых столбцах
    key = ["Mobile_Subs_per100", "Internet_Users_Pct", "GDP_per_capita_USD", "Population",
           "Mobile_Data_Traffic_PB", "Avg_Traffic_Per_User_GB"]
    m = m.dropna(subset=key)
    m["Fixed_Broadband_per100"] = m["Fixed_Broadband_per100"].fillna(0)   # Replace Values null -> 0
    m["Urban_Pop_Pct"] = m["Urban_Pop_Pct"].fillna(m["Urban_Pop_Pct"].median())
    m["Launch_5G_Year"] = m["Launch_5G_Year"].fillna(0).astype(int)
    m["Launch_4G_Year"] = m["Launch_4G_Year"].fillna(0).astype(int)
    # Merge Columns
    m["Key"] = m["Country_Code"] + "_" + m["Year"].astype(str)
    m["Country_Label"] = m["Country_Name"] + " (" + m["Country_Code"] + ")"
    # Custom / Conditional Columns
    m["Is_CIS"] = np.where(m["Country_Code"].isin(CIS), "CIS", "Non-CIS")
    m["Period"] = pd.cut(m["Year"], [2005, 2010, 2015, 2020, 2026],
                         labels=["2006-2010", "2011-2015", "2016-2020", "2021-2026"]).astype(str)
    m["Data_Type"] = np.where(m["Year"] <= 2024, "Historical", "Nowcast")
    m["Consumption_Tier"] = np.select(
        [m["Avg_Traffic_Per_User_GB"] < 1, m["Avg_Traffic_Per_User_GB"] < 5, m["Avg_Traffic_Per_User_GB"] < 15],
        ["Low", "Medium", "High"], default="Ultra-High")
    m["Mobile_Data_Traffic_TB"] = (m["Mobile_Data_Traffic_PB"] * 1000).round(2)
    m["Population_Mln"] = (m["Population"] / 1e6).round(4)
    order = ["Key", "Country_Code", "Country_Name", "Country_Label", "Region", "Income_Group", "Is_CIS",
             "Capital_City", "Latitude", "Longitude", "Year", "Period", "Data_Type", "Population", "Population_Mln",
             "GDP_per_capita_USD", "Mobile_Subs_per100", "Internet_Users_Pct", "Fixed_Broadband_per100",
             "Urban_Pop_Pct", "Smartphone_Penetration_Pct", "3G_Coverage_Pct", "4G_Coverage_Pct", "5G_Coverage_Pct",
             "4G_5G_Coverage_Pct", "Avg_Download_Speed_Mbps", "Cost_Per_1GB_USD", "Mobile_Internet_Users_Mln",
             "Avg_Traffic_Per_User_GB", "Mobile_Data_Traffic_PB", "Mobile_Data_Traffic_TB", "Consumption_Tier",
             "Dominant_Network", "Tariff_Type", "Tariff_Package", "Launch_4G_Year", "Launch_5G_Year",
             "WB_Data_Status"]
    m = m[order].sort_values(["Country_Code", "Year"]).reset_index(drop=True)
    for c in ["GDP_per_capita_USD", "Mobile_Subs_per100", "Internet_Users_Pct", "Fixed_Broadband_per100",
              "Urban_Pop_Pct"]:
        m[c] = m[c].round(3)
    m["Population"] = m["Population"].round(0).astype("int64")
    # Q7 Group By Region + Year
    g = m.groupby(["Region", "Year"]).agg(
        Countries=("Country_Code", "nunique"),
        Population_Mln=("Population_Mln", "sum"),
        Mobile_Internet_Users_Mln=("Mobile_Internet_Users_Mln", "sum"),
        Total_Traffic_PB=("Mobile_Data_Traffic_PB", "sum"),
        Avg_Traffic_Per_User_GB=("Avg_Traffic_Per_User_GB", "mean"),
        Median_Traffic_Per_User_GB=("Avg_Traffic_Per_User_GB", "median"),
        Avg_Internet_Users_Pct=("Internet_Users_Pct", "mean"),
        Avg_Mobile_Subs_per100=("Mobile_Subs_per100", "mean"),
        Avg_4G_5G_Coverage_Pct=("4G_5G_Coverage_Pct", "mean"),
        Avg_Cost_Per_1GB_USD=("Cost_Per_1GB_USD", "mean"),
        Avg_GDP_per_capita_USD=("GDP_per_capita_USD", "mean"),
    ).reset_index().round(4)
    g["Traffic_Share_Pct"] = (100 * g["Total_Traffic_PB"] / g.groupby("Year")["Total_Traffic_PB"].transform("sum")).round(3)
    return m, g


# ----------------------------------------------------------------------------------------
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SEC_FILL = PatternFill("solid", fgColor="D9E1F2")
HDR_FONT = Font(bold=True, color="FFFFFF")
THIN = Border(*(Side(style="thin", color="BFBFBF"),) * 4)


def style_header(ws, row, c1, c2):
    for c in range(c1, c2 + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.font = HDR_FILL, HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def section(ws, row, text, width=8):
    ws.cell(row=row, column=1, value=text).font = Font(bold=True, size=12, color="1F4E78")
    for c in range(1, width + 1):
        ws.cell(row=row, column=c).fill = SEC_FILL


def add_formulas_sheet(wb, m):
    ws = wb.create_sheet("Excel_Formulas_Stats", 1)
    n = len(m) + 1                     # последняя строка данных на листе Clean_Master_Data
    cols = {name: get_column_letter(i + 1) for i, name in enumerate(m.columns)}

    def rng(col):
        return f"Clean_Master_Data!${cols[col]}$2:${cols[col]}${n}"

    ws["A1"] = "Excel формулалары негізіндегі статистика және болжау (автоматты қайта есептеу)"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws["A2"] = f"Дереккөз: Clean_Master_Data ({len(m)} жол). Функциялар: SUM, AVERAGE, MIN, MAX, MEDIAN, COUNT, " \
               "COUNTIFS, SUMIFS, AVERAGEIFS, IF, IFS, IFERROR, XLOOKUP, INDEX/MATCH, FILTER, SORT, UNIQUE, CORREL, STDEV.S, VAR.S, " \
               "LINEST, SLOPE, INTERCEPT, RSQ, FORECAST.LINEAR, FORECAST.ETS, GROWTH, PERCENTILE.INC, QUARTILE.INC"
    ws["A2"].font = Font(italic=True, size=9)

    # ---------------- Блок 1: сипаттамалық статистика
    r = 4
    section(ws, r, "1. Сипаттамалық статистика (2006–2026 жж. барлық деректер)")
    metrics = ["Avg_Traffic_Per_User_GB", "Mobile_Data_Traffic_PB", "Cost_Per_1GB_USD", "Internet_Users_Pct",
               "GDP_per_capita_USD", "4G_5G_Coverage_Pct"]
    r += 1
    ws.cell(row=r, column=1, value="Функция")
    for j, mt in enumerate(metrics):
        ws.cell(row=r, column=2 + j, value=mt)
    style_header(ws, r, 1, 1 + len(metrics))
    funcs = [("SUM", "=SUM({R})"), ("AVERAGE", "=AVERAGE({R})"), ("MIN", "=MIN({R})"), ("MAX", "=MAX({R})"),
             ("MEDIAN", "=MEDIAN({R})"), ("COUNT", "=COUNT({R})"), ("STDEV.S", "=_xlfn.STDEV.S({R})"),
             ("VAR.S", "=_xlfn.VAR.S({R})"), ("PERCENTILE.INC 90%", "=_xlfn.PERCENTILE.INC({R},0.9)"),
             ("QUARTILE.INC Q1", "=_xlfn.QUARTILE.INC({R},1)"), ("QUARTILE.INC Q3", "=_xlfn.QUARTILE.INC({R},3)"),
             ("IQR (Q3-Q1)", "=_xlfn.QUARTILE.INC({R},3)-_xlfn.QUARTILE.INC({R},1)"),
             ("Коэф. вариации, %", "=IFERROR(_xlfn.STDEV.S({R})/AVERAGE({R})*100,0)")]
    for name, f in funcs:
        r += 1
        ws.cell(row=r, column=1, value=name).font = Font(bold=True)
        for j, mt in enumerate(metrics):
            c = ws.cell(row=r, column=2 + j, value=f.replace("{R}", rng(mt)))
            c.number_format = "#,##0.00"
            c.border = THIN

    # ---------------- Блок 2: COUNTIFS / SUMIFS / AVERAGEIFS по уровням и регионам
    r += 2
    section(ws, r, "2. COUNTIFS / SUMIFS / AVERAGEIFS: Consumption_Tier және өңірлер бойынша үлестірім")
    r += 1
    ws.cell(row=r, column=1, value="Талдау жылы:")
    ws.cell(row=r, column=2, value=2024).font = Font(bold=True, color="C00000")
    year_cell = f"$B${r}"
    r += 1
    heads = ["Consumption_Tier", "COUNTIFS (все годы)", "COUNTIFS (год)", "Доля в году, %", "SUMIFS трафик ПБ (год)"]
    for j, h in enumerate(heads):
        ws.cell(row=r, column=1 + j, value=h)
    style_header(ws, r, 1, len(heads))
    tier_start = r + 1
    for tier in ["Low", "Medium", "High", "Ultra-High"]:
        r += 1
        ws.cell(row=r, column=1, value=tier)
        ws.cell(row=r, column=2, value=f'=COUNTIFS({rng("Consumption_Tier")},A{r})')
        ws.cell(row=r, column=3, value=f'=COUNTIFS({rng("Consumption_Tier")},A{r},{rng("Year")},{year_cell})')
        ws.cell(row=r, column=4, value=f'=IFERROR(C{r}/SUM($C${tier_start}:$C${tier_start + 3})*100,0)').number_format = "0.0"
        ws.cell(row=r, column=5, value=f'=SUMIFS({rng("Mobile_Data_Traffic_PB")},{rng("Consumption_Tier")},A{r},{rng("Year")},{year_cell})').number_format = "#,##0.0"
    r += 2
    heads = ["Region", "Стран (COUNTIFS)", "SUMIFS трафик ПБ", "AVERAGEIFS ГБ/мес", "AVERAGEIFS цена 1 ГБ $",
             "Уровень (IFS)", "Флаг > среднего (IF)"]
    for j, h in enumerate(heads):
        ws.cell(row=r, column=1 + j, value=h)
    style_header(ws, r, 1, len(heads))
    reg_start = r + 1
    for reg in sorted(m["Region"].unique()):
        r += 1
        ws.cell(row=r, column=1, value=reg)
        ws.cell(row=r, column=2, value=f'=COUNTIFS({rng("Region")},A{r},{rng("Year")},{year_cell})')
        ws.cell(row=r, column=3, value=f'=SUMIFS({rng("Mobile_Data_Traffic_PB")},{rng("Region")},A{r},{rng("Year")},{year_cell})').number_format = "#,##0.0"
        ws.cell(row=r, column=4, value=f'=IFERROR(AVERAGEIFS({rng("Avg_Traffic_Per_User_GB")},{rng("Region")},A{r},{rng("Year")},{year_cell}),0)').number_format = "0.00"
        ws.cell(row=r, column=5, value=f'=IFERROR(AVERAGEIFS({rng("Cost_Per_1GB_USD")},{rng("Region")},A{r},{rng("Year")},{year_cell}),0)').number_format = "0.000"
        ws.cell(row=r, column=6, value=f'=_xlfn.IFS(D{r}<1,"Low",D{r}<5,"Medium",D{r}<15,"High",TRUE,"Ultra-High")')
    reg_end = r
    for rr in range(reg_start, reg_end + 1):
        ws.cell(row=rr, column=7, value=f'=IF(D{rr}>AVERAGE($D${reg_start}:$D${reg_end}),"Выше среднего","Ниже среднего")')

    # ---------------- Блок 3: временной ряд Казахстана
    r += 2
    section(ws, r, "3. Казахстан (KAZ): временной ряд 2006–2026 через SUMIFS / XLOOKUP / INDEX-MATCH / IFERROR")
    r += 1
    ws.cell(row=r, column=1, value="Код страны:")
    ws.cell(row=r, column=2, value="KAZ").font = Font(bold=True, color="C00000")
    cc = f"$B${r}"
    r += 1
    heads = ["Year", "Трафик ПБ (SUMIFS)", "ГБ/мес (XLOOKUP)", "Цена 1 ГБ $ (INDEX/MATCH)", "Рост YoY, % (IFERROR)",
             "Уровень (IFS)", "Скользящее среднее 3 г.", "Интернет, % (XLOOKUP)"]
    for j, h in enumerate(heads):
        ws.cell(row=r, column=1 + j, value=h)
    style_header(ws, r, 1, len(heads))
    ts_start = r + 1
    for y in YEARS:
        r += 1
        ws.cell(row=r, column=1, value=y)
        ws.cell(row=r, column=2, value=f'=SUMIFS({rng("Mobile_Data_Traffic_PB")},{rng("Country_Code")},{cc},{rng("Year")},A{r})').number_format = "#,##0.00"
        ws.cell(row=r, column=3, value=f'=_xlfn.XLOOKUP({cc}&"_"&A{r},{rng("Key")},{rng("Avg_Traffic_Per_User_GB")},"нет данных")').number_format = "0.000"
        ws.cell(row=r, column=4, value=f'=IFERROR(INDEX({rng("Cost_Per_1GB_USD")},MATCH({cc}&"_"&A{r},{rng("Key")},0)),"н/д")').number_format = "0.000"
        ws.cell(row=r, column=5, value=("=\"-\"" if y == 2006 else f"=IFERROR((B{r}/B{r - 1}-1)*100,\"-\")")).number_format = "0.0"
        ws.cell(row=r, column=6, value=f'=_xlfn.IFS(C{r}<1,"Low",C{r}<5,"Medium",C{r}<15,"High",TRUE,"Ultra-High")')
        ws.cell(row=r, column=7, value=(f"=AVERAGE(C{r - 2}:C{r})" if y >= 2008 else "=\"-\"")).number_format = "0.000"
        ws.cell(row=r, column=8, value=f'=_xlfn.XLOOKUP({cc}&"_"&A{r},{rng("Key")},{rng("Internet_Users_Pct")},"н/д")').number_format = "0.0"
    ts_end = r
    X = f"$A${ts_start}:$A${ts_end}"
    Yb = f"$B${ts_start}:$B${ts_end}"
    Yc = f"$C${ts_start}:$C${ts_end}"

    # ---------------- Блок 4: регрессия и корреляция
    r += 2
    section(ws, r, "4. Корреляция и регрессия: CORREL, SLOPE, INTERCEPT, LINEST, RSQ")
    r += 1
    stats = [
        ("CORREL(ВВП на душу, ГБ/мес) — весь массив", f'=CORREL({rng("GDP_per_capita_USD")},{rng("Avg_Traffic_Per_User_GB")})'),
        ("CORREL(Цена 1 ГБ, ГБ/мес)", f'=CORREL({rng("Cost_Per_1GB_USD")},{rng("Avg_Traffic_Per_User_GB")})'),
        ("CORREL(Покрытие 4G/5G, ГБ/мес)", f'=CORREL({rng("4G_5G_Coverage_Pct")},{rng("Avg_Traffic_Per_User_GB")})'),
        ("CORREL(Смартфоны %, ГБ/мес)", f'=CORREL({rng("Smartphone_Penetration_Pct")},{rng("Avg_Traffic_Per_User_GB")})'),
        ("CORREL(Год, трафик KAZ)", f"=CORREL({X},{Yb})"),
        ("SLOPE: прирост ГБ/мес KAZ в год", f"=SLOPE({Yc},{X})"),
        ("INTERCEPT (KAZ)", f"=INTERCEPT({Yc},{X})"),
        ("LINEST: наклон (INDEX(LINEST(),1,1))", f"=INDEX(LINEST({Yc},{X}),1,1)"),
        ("LINEST: свободный член (INDEX(LINEST(),1,2))", f"=INDEX(LINEST({Yc},{X}),1,2)"),
        ("LINEST stats: R² (INDEX(LINEST(,,TRUE,TRUE),3,1))", f"=INDEX(LINEST({Yc},{X},TRUE,TRUE),3,1)"),
        ("RSQ (контроль R²)", f"=RSQ({Yc},{X})"),
        ("CAGR трафика KAZ 2014–2024, %", f'=IFERROR(((SUMIFS({Yb},{X},2024)/SUMIFS({Yb},{X},2014))^(1/10)-1)*100,0)'),
    ]
    for name, f in stats:
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=4, value=f).number_format = "0.0000"
        ws.cell(row=r, column=4).font = Font(bold=True)
        r += 1

    # ---------------- Блок 5: прогноз
    r += 1
    section(ws, r, "5. Прогноз Казахстана 2027–2034: FORECAST.LINEAR, FORECAST.ETS, GROWTH (экспоненциальный тренд)")
    r += 1
    heads = ["Year", "FORECAST.LINEAR ГБ/мес", "FORECAST.ETS ГБ/мес", "GROWTH ГБ/мес", "FORECAST.ETS трафик ПБ",
             "GROWTH трафик ПБ"]
    for j, h in enumerate(heads):
        ws.cell(row=r, column=1 + j, value=h)
    style_header(ws, r, 1, len(heads))
    fc_start = r + 1
    for y in range(2027, 2035):
        r += 1
        ws.cell(row=r, column=1, value=y)
        ws.cell(row=r, column=2, value=f"=_xlfn.FORECAST.LINEAR(A{r},{Yc},{X})").number_format = "0.00"
        ws.cell(row=r, column=3, value=f"=_xlfn.FORECAST.ETS(A{r},{Yc},{X},1,1)").number_format = "0.00"
        ws.cell(row=r, column=4, value=f"=GROWTH({Yc},{X},A{r})").number_format = "0.00"
        ws.cell(row=r, column=5, value=f"=_xlfn.FORECAST.ETS(A{r},{Yb},{X},1,1)").number_format = "#,##0"
        ws.cell(row=r, column=6, value=f"=GROWTH({Yb},{X},A{r})").number_format = "#,##0"

    # ---------------- Блок 6: поиск
    r += 2
    section(ws, r, "6. Интерактивный поиск XLOOKUP / INDEX-MATCH (измените код страны и год)")
    r += 1
    ws.cell(row=r, column=1, value="Страна (ISO3):"); ws.cell(row=r, column=2, value="USA").font = Font(bold=True, color="C00000")
    ws.cell(row=r + 1, column=1, value="Год:"); ws.cell(row=r + 1, column=2, value=2024).font = Font(bold=True, color="C00000")
    lk = f'$B${r}&"_"&$B${r + 1}'
    look = [("Название страны", "Country_Name"), ("Регион", "Region"), ("ГБ/мес на пользователя", "Avg_Traffic_Per_User_GB"),
            ("Трафик, ПБ", "Mobile_Data_Traffic_PB"), ("Цена 1 ГБ, $", "Cost_Per_1GB_USD"),
            ("Уровень потребления", "Consumption_Tier"), ("Доминирующая сеть", "Dominant_Network")]
    for i, (lab, col) in enumerate(look):
        ws.cell(row=r + i, column=4, value=lab).font = Font(bold=True)
        ws.cell(row=r + i, column=5, value=f'=_xlfn.XLOOKUP({lk},{rng("Key")},{rng(col)},"не найдено")')
        ws.cell(row=r + i, column=6, value=f'=IFERROR(INDEX({rng(col)},MATCH({lk},{rng("Key")},0)),"не найдено")')
    ws.cell(row=r - 1, column=5, value="XLOOKUP").font = Font(bold=True)
    ws.cell(row=r - 1, column=6, value="INDEX/MATCH").font = Font(bold=True)

    # ---------------- Блок 7: Динамические массивы FILTER, SORT, UNIQUE
    r += 9
    section(ws, r, "7. Динамикалық талдау: UNIQUE, SORT, FILTER (Өңірлер және 2024 ж. ТМД елдері)")
    r += 1
    ws.cell(row=r, column=1, value="Бірегей өңірлер (UNIQUE + SORT)").font = Font(bold=True)
    ws.cell(row=r, column=3, value="2024 ж. ТМД елдері (FILTER)").font = Font(bold=True)
    ws.cell(row=r, column=5, value="ГБ/ай (XLOOKUP)").font = Font(bold=True)
    r += 1
    ws.cell(row=r, column=1, value=f"=_xlfn.SORT(_xlfn.UNIQUE({rng('Region')}))")
    ws.cell(row=r, column=3, value=f'=_xlfn.SORT(_xlfn.FILTER({rng("Country_Name")},({rng("Is_CIS")}="CIS")*({rng("Year")}=2024)))')
    ws.cell(row=r, column=5, value=f'=IF(C{r}="","",_xlfn.XLOOKUP(C{r}&"_2024",{rng("Country_Name")}&"_"&{rng("Year")},{rng("Avg_Traffic_Per_User_GB")},""))')

    ws.column_dimensions["A"].width = 44
    for c in "BCDEFGH":
        ws.column_dimensions[c].width = 22

    # Графики
    ch = LineChart()
    ch.title = "Казахстан: средний трафик на пользователя, ГБ/мес"
    ch.y_axis.title, ch.x_axis.title = "ГБ/мес", "Год"
    ch.add_data(Reference(ws, min_col=3, min_row=ts_start - 1, max_row=ts_end), titles_from_data=True)
    ch.add_data(Reference(ws, min_col=7, min_row=ts_start - 1, max_row=ts_end), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=ts_start, max_row=ts_end))
    ch.height, ch.width = 8, 16
    ws.add_chart(ch, "J4")
    bc = BarChart()
    bc.title = "Прогноз 2027–2034 (FORECAST.ETS vs GROWTH), ГБ/мес"
    bc.add_data(Reference(ws, min_col=3, max_col=4, min_row=fc_start - 1, max_row=fc_start + 7), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=1, min_row=fc_start, max_row=fc_start + 7))
    bc.height, bc.width = 8, 16
    ws.add_chart(bc, "J22")
    ws.freeze_panes = "B4"


def write_excel(m, g):
    readme = pd.DataFrame({
        "Лист": ["Clean_Master_Data", "Excel_Formulas_Stats", "Group_By_Summary", "KZ_Regions", "Data_Dictionary"],
        "Содержание": ["Очищенный мастер-датасет (Merge/Append/Conditional Column) 2006–2026",
                       "Живые формулы Excel: статистика, COUNTIFS/SUMIFS, XLOOKUP, регрессия, FORECAST.ETS",
                       "Group By: Region × Year (агрегаты)", "Регионы РК (формат БНС АСПиР РК)",
                       "Описание полей"]})
    kz = pd.read_excel(RAW / "kz_regions_stat_gov_synth.xlsx")
    with pd.ExcelWriter(MASTER, engine="openpyxl") as xw:
        m.to_excel(xw, sheet_name="Clean_Master_Data", index=False)
        g.to_excel(xw, sheet_name="Group_By_Summary", index=False)
        kz.to_excel(xw, sheet_name="KZ_Regions", index=False)
        readme.to_excel(xw, sheet_name="Data_Dictionary", index=False)
    wb = load_workbook(MASTER)
    ws = wb["Clean_Master_Data"]
    ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    t = Table(displayName="tblMaster", ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = "D2"
    for i, col in enumerate(m.columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(11, min(28, len(col) + 2))
    wg = wb["Group_By_Summary"]
    tg = Table(displayName="tblGroupBy", ref=f"A1:{get_column_letter(wg.max_column)}{wg.max_row}")
    tg.tableStyleInfo = TableStyleInfo(name="TableStyleMedium4", showRowStripes=True)
    wg.add_table(tg)
    for i in range(1, wg.max_column + 1):
        wg.column_dimensions[get_column_letter(i)].width = 20
    add_formulas_sheet(wb, m)
    wb.calculation.fullCalcOnLoad = True
    wb.save(MASTER)


def main():
    m, g = build_master()
    write_excel(m, g)
    m.to_csv(OUT / "clean_master_data.csv", index=False, encoding="utf-8-sig")
    g.to_csv(OUT / "group_by_region_year.csv", index=False, encoding="utf-8-sig")
    print(f"Master: {len(m)} rows x {m.shape[1]} cols, countries={m.Country_Code.nunique()}, "
          f"years={m.Year.min()}-{m.Year.max()}")
    print(m["Consumption_Tier"].value_counts().to_string())
    print(f"GroupBy: {len(g)} rows -> {MASTER}")


if __name__ == "__main__":
    main()
