# -*- coding: utf-8 -*-
"""
Генератор Power BI Project (.pbip) с полной TMDL-моделью (Star Schema + 56 DAX-мер)
и отчетом (report.json) на 10 страниц с визуализациями по всем этапам и 10 ML-методам.

Выход: powerbi/pbip/MobileInternetDashboard.pbip
"""
import json
import uuid
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
PBIP_DIR = ROOT / "powerbi" / "pbip"
SM_DIR = PBIP_DIR / "MobileInternetDashboard.SemanticModel"
RPT_DIR = PBIP_DIR / "MobileInternetDashboard.Report"
DEF_DIR = SM_DIR / "definition"
TBL_DIR = DEF_DIR / "tables"

for d in [PBIP_DIR, SM_DIR, RPT_DIR, DEF_DIR, TBL_DIR]:
    d.mkdir(parents=True, exist_ok=True)


def tmdl_dtype(series):
    if pd.api.types.is_integer_dtype(series):
        return "int64", "0"
    if pd.api.types.is_float_dtype(series):
        return "double", "#,##0.00"
    return "string", None


def sanitize_col(name):
    return f"'{name}'" if any(ch in name for ch in " -/()%$") else name


def make_csv_table_tmdl(table_name, csv_path, measures=None, extra_m=None):
    df = pd.read_csv(csv_path, nrows=200)
    lines = [f"table {table_name}", f"\tlineageTag: {uuid.uuid4()}", ""]

    if measures:
        for m_name, m_expr, m_fmt in measures:
            lines.append(f"\tmeasure '{m_name}' =")
            for ln in m_expr.strip().splitlines():
                lines.append(f"\t\t\t{ln}")
            if m_fmt:
                lines.append(f"\t\tformatString: {m_fmt}")
            lines.append(f"\t\tlineageTag: {uuid.uuid4()}")
            lines.append("")

    for col in df.columns:
        dt, fmt = tmdl_dtype(df[col])
        sc = sanitize_col(col)
        lines.append(f"\tcolumn {sc}")
        lines.append(f"\t\tdataType: {dt}")
        if fmt:
            lines.append(f"\t\tformatString: {fmt}")
        lines.append(f"\t\tlineageTag: {uuid.uuid4()}")
        lines.append(f"\t\tsummarizeBy: {'none' if dt == 'string' or col in ('Year', 'Год', 'Cluster_ID', 'k', 'Epoch') else 'sum'}")
        lines.append(f"\t\tsourceColumn: {col}")
        lines.append("")

    # Power Query M expression
    m_types = []
    for col in df.columns:
        dt, _ = tmdl_dtype(df[col])
        pq_t = "Int64.Type" if dt == "int64" else ("type number" if dt == "double" else "type text")
        m_types.append(f'{{"{col}", {pq_t}}}')

    win_path = str(csv_path).replace("/", "\\")
    lines.append(f"\tpartition {table_name} = m")
    lines.append("\t\tmode: import")
    lines.append("\t\tsource =")
    lines.append("\t\t\tlet")
    lines.append(f'\t\t\t    Source = Csv.Document(File.Contents("{win_path}"),[Delimiter=",", Columns={len(df.columns)}, Encoding=65001, QuoteStyle=QuoteStyle.Csv]),')
    lines.append('\t\t\t    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),')
    lines.append(f'\t\t\t    ChangedType = Table.TransformColumnTypes(PromotedHeaders, {{{", ".join(m_types)}}}, "en-US")')
    if extra_m:
        lines.append(f'\t\t\t    ,{extra_m}')
    else:
        lines.append("\t\t\tin")
        lines.append("\t\t\t    ChangedType")

    (TBL_DIR / f"{table_name}.tmdl").write_text("\n".join(lines), encoding="utf-8")


def make_dim_calendar_tmdl():
    tmdl = f"""table Dim_Calendar
\tlineageTag: {uuid.uuid4()}

\tcolumn Year
\t\tdataType: int64
\t\tformatString: 0
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Year

\tcolumn Period
\t\tdataType: string
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Period

\tcolumn Is_Forecast_Year
\t\tdataType: string
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Is_Forecast_Year

\tpartition Dim_Calendar = m
\t\tmode: import
\t\tsource =
\t\t\tlet
\t\t\t    Years = List.Numbers(2006, 29, 1),
\t\t\t    ToTable = Table.FromList(Years, Splitter.SplitByNothing(), {{"Year"}}, null, ExtraValues.Error),
\t\t\t    Typed = Table.TransformColumnTypes(ToTable, {{"Year", Int64.Type}}),
\t\t\t    AddPeriod = Table.AddColumn(Typed, "Period", each if [Year] <= 2010 then "2006-2010 (3G)" else if [Year] <= 2015 then "2011-2015 (4G)" else if [Year] <= 2020 then "2016-2020 (COVID)" else if [Year] <= 2026 then "2021-2026 (5G)" else "2027-2034 (Forecast)", type text),
\t\t\t    AddFlag = Table.AddColumn(AddPeriod, "Is_Forecast_Year", each if [Year] > 2026 then "Forecast" else "Historical/Nowcast", type text)
\t\t\tin
\t\t\t    AddFlag
"""
    (TBL_DIR / "Dim_Calendar.tmdl").write_text(tmdl, encoding="utf-8")


def make_dim_country_tmdl():
    win_path = str(ROOT / "data" / "processed" / "clean_master_data.csv").replace("/", "\\")
    tmdl = f"""table Dim_Country
\tlineageTag: {uuid.uuid4()}

\tcolumn Country_Code
\t\tdataType: string
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Country_Code

\tcolumn Country_Name
\t\tdataType: string
\t\tdataCategory: Country
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Country_Name

\tcolumn Region
\t\tdataType: string
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Region

\tcolumn Income_Group
\t\tdataType: string
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Income_Group

\tcolumn Is_CIS
\t\tdataType: string
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Is_CIS

\tpartition Dim_Country = m
\t\tmode: import
\t\tsource =
\t\t\tlet
\t\t\t    Source = Csv.Document(File.Contents("{win_path}"),[Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
\t\t\t    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
\t\t\t    Sel = Table.SelectColumns(Promoted, {{"Country_Code", "Country_Name", "Region", "Income_Group", "Is_CIS"}}),
\t\t\t    Dedup = Table.Distinct(Sel, {{"Country_Code"}}),
\t\t\t    Typed = Table.TransformColumnTypes(Dedup, {{{{"Country_Code", type text}}, {{"Country_Name", type text}}, {{"Region", type text}}, {{"Income_Group", type text}}, {{"Is_CIS", type text}}}})
\t\t\tin
\t\t\t    Typed
"""
    (TBL_DIR / "Dim_Country.tmdl").write_text(tmdl, encoding="utf-8")


def make_dim_region_tmdl():
    win_path = str(ROOT / "data" / "processed" / "group_by_region_year.csv").replace("/", "\\")
    tmdl = f"""table Dim_Region
\tlineageTag: {uuid.uuid4()}

\tcolumn Region
\t\tdataType: string
\t\tlineageTag: {uuid.uuid4()}
\t\tsummarizeBy: none
\t\tsourceColumn: Region

\tpartition Dim_Region = m
\t\tmode: import
\t\tsource =
\t\t\tlet
\t\t\t    Source = Csv.Document(File.Contents("{win_path}"),[Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
\t\t\t    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
\t\t\t    Sel = Table.SelectColumns(Promoted, {{"Region"}}),
\t\t\t    Dedup = Table.Distinct(Sel, {{"Region"}}),
\t\t\t    Typed = Table.TransformColumnTypes(Dedup, {{{{"Region", type text}}}})
\t\t\tin
\t\t\t    Typed
"""
    (TBL_DIR / "Dim_Region.tmdl").write_text(tmdl, encoding="utf-8")


def build_semantic_model():
    # Основные DAX-меры привязываем к Fact_Mobile_Usage и ML-таблицам
    fact_measures = [
        ("Total Traffic (PB)", "SUM(Fact_Mobile_Usage[Mobile_Data_Traffic_PB])", "#,##0.0"),
        ("Total Traffic (EB)", "DIVIDE([Total Traffic (PB)], 1000, 0)", "#,##0.00"),
        ("Avg Traffic Per User (GB/mo)", "AVERAGE(Fact_Mobile_Usage[Avg_Traffic_Per_User_GB])", "#,##0.00"),
        ("Total Mobile Internet Users (Mln)", "SUM(Fact_Mobile_Usage[Mobile_Internet_Users_Mln])", "#,##0.0"),
        ("Global Avg Cost per 1GB ($)", "AVERAGE(Fact_Mobile_Usage[Cost_Per_1GB_USD])", "$#,##0.00"),
        ("Global 4G/5G Coverage (%)", "AVERAGE(Fact_Mobile_Usage[4G_5G_Coverage_Pct])", "0.00"),
        ("Traffic YoY Growth (%)",
         "VAR CurrYear = MAX(Dim_Calendar[Year])\nVAR CurrVal = [Total Traffic (PB)]\nVAR PrevVal = CALCULATE([Total Traffic (PB)], REMOVEFILTERS(Dim_Calendar), Dim_Calendar[Year] = CurrYear - 1)\nRETURN IF(NOT ISBLANK(PrevVal) && PrevVal > 0, DIVIDE(CurrVal - PrevVal, PrevVal), BLANK())",
         "0.0%"),
        ("Traffic CAGR 2006-2026 (%)",
         "VAR ValStart = CALCULATE([Total Traffic (PB)], Dim_Calendar[Year] = 2006)\nVAR ValEnd = CALCULATE([Total Traffic (PB)], Dim_Calendar[Year] = 2026)\nRETURN IF(ValStart > 0 && ValEnd > 0, POWER(DIVIDE(ValEnd, ValStart), 1 / 20) - 1, BLANK())",
         "0.0%"),
        ("KAZ Traffic (PB)", 'CALCULATE([Total Traffic (PB)], Dim_Country[Country_Code] = "KAZ")', "#,##0.0"),
        ("KAZ Avg Traffic (GB/mo)", 'CALCULATE([Avg Traffic Per User (GB/mo)], Dim_Country[Country_Code] = "KAZ")', "0.00"),
        ("KAZ Cost per 1GB ($)", 'CALCULATE([Global Avg Cost per 1GB ($)], Dim_Country[Country_Code] = "KAZ")', "$#,##0.00"),
        ("KAZ Share in CIS Traffic (%)", 'DIVIDE([KAZ Traffic (PB)], CALCULATE([Total Traffic (PB)], Dim_Country[Is_CIS] = "CIS"), 0)', "0.0%"),
        ("Avg GDP per Capita ($)", "AVERAGE(Fact_Mobile_Usage[GDP_per_capita_USD])", "$#,##0"),
        ("Avg Internet Penetration (%)", "AVERAGE(Fact_Mobile_Usage[Internet_Users_Pct])", "0.0"),
        ("Avg Smartphone Penetration (%)", "AVERAGE(Fact_Mobile_Usage[Smartphone_Penetration_Pct])", "0.0"),
        ("Avg Download Speed (Mbps)", "AVERAGE(Fact_Mobile_Usage[Avg_Download_Speed_Mbps])", "0.0"),
        ("Avg 3G Coverage (%)", "AVERAGE(Fact_Mobile_Usage[3G_Coverage_Pct])", "0.0"),
        ("Avg 4G Coverage (%)", "AVERAGE(Fact_Mobile_Usage[4G_Coverage_Pct])", "0.0"),
        ("Avg 5G Coverage (%)", "AVERAGE(Fact_Mobile_Usage[5G_Coverage_Pct])", "0.0"),
        ("Countries With 5G Count", "CALCULATE(DISTINCTCOUNT(Fact_Mobile_Usage[Country_Code]), Fact_Mobile_Usage[5G_Coverage_Pct] >= 5)", "0"),
        ("Ultra-High Tier Share (%)", 'DIVIDE(CALCULATE(COUNTROWS(Fact_Mobile_Usage), Fact_Mobile_Usage[Consumption_Tier] = "Ultra-High"), COUNTROWS(Fact_Mobile_Usage), 0)', "0.0%"),
    ]

    make_dim_calendar_tmdl()
    make_dim_country_tmdl()
    make_dim_region_tmdl()

    make_csv_table_tmdl("Fact_Mobile_Usage", ROOT / "data" / "processed" / "clean_master_data.csv", measures=fact_measures)
    make_csv_table_tmdl("Fact_Group_By", ROOT / "data" / "processed" / "group_by_region_year.csv")

    ml_tables = {
        "ML_00_Benchmark": (ROOT / "output" / "ml_results" / "00_models_benchmark.csv", [
            ("Benchmark Models Count", "COUNTROWS(ML_00_Benchmark)", "0")
        ]),
        "ML_01_Regression": (ROOT / "output" / "ml_results" / "01_regression_results.csv", [
            ("Reg Actual Traffic (PB)", "AVERAGE(ML_01_Regression[Actual_Traffic_PB])", "#,##0.0"),
            ("Reg Predicted Traffic (PB)", "AVERAGE(ML_01_Regression[Predicted_Traffic_PB])", "#,##0.0"),
            ("Reg Best R2 Score", "MAX(ML_01_Regression[R2_Test])", "0.0000"),
            ("Reg Best R2 Log Score", "MAX(ML_01_Regression[R2_Log_Test])", "0.0000"),
            ("Reg R2 (PB)", "AVERAGE(ML_01_Regression[R2_Test])", "0.0000"),
            ("Reg R2 (Log)", "AVERAGE(ML_01_Regression[R2_Log_Test])", "0.0000"),
        ]),
        "ML_02_Clustering": (ROOT / "output" / "ml_results" / "02_clustering_results.csv", [
            ("Cluster Silhouette Score", "MAX(ML_02_Clustering[Silhouette_Score])", "0.0000"),
            ("Cluster Countries Count", "DISTINCTCOUNT(ML_02_Clustering[Country_Code])", "0"),
            ("Cluster Avg Traffic (GB/mo)", "AVERAGE(ML_02_Clustering[Avg_Traffic_Per_User_GB])", "0.00"),
        ]),
        "ML_03_Classification": (ROOT / "output" / "ml_results" / "03_classification_results.csv", [
            ("Clf Best Accuracy", "MAX(ML_03_Classification[Accuracy])", "0.00%"),
            ("Clf Best F1 Weighted", "MAX(ML_03_Classification[F1_Weighted])", "0.00%"),
            ("Clf Accuracy", "AVERAGE(ML_03_Classification[Accuracy])", "0.00%"),
            ("Clf F1", "AVERAGE(ML_03_Classification[F1_Weighted])", "0.00%"),
        ]),
        "ML_03_ConfusionMatrix": (ROOT / "output" / "ml_results" / "03_confusion_matrix.csv", [
            ("CM Total Predictions", "SUM(ML_03_ConfusionMatrix[Count])", "#,##0"),
        ]),
        "ML_04_AssociationRules": (ROOT / "output" / "ml_results" / "04_association_rules.csv", [
            ("Rules Total Count", "COUNTROWS(ML_04_AssociationRules)", "0"),
            ("Rules Max Lift", "MAX(ML_04_AssociationRules[Lift])", "0.00"),
            ("Rules Avg Confidence", "AVERAGE(ML_04_AssociationRules[Confidence])", "0.0%"),
        ]),
        "ML_05_TimeSeries": (ROOT / "output" / "ml_results" / "05_timeseries_forecast.csv", [
            ("TS Actual GB", "AVERAGE(ML_05_TimeSeries[Actual_Avg_GB])", "0.00"),
            ("TS ETS Forecast GB", "AVERAGE(ML_05_TimeSeries[ETS_Fitted_Or_Forecast])", "0.00"),
            ("TS ARIMA Forecast GB", "AVERAGE(ML_05_TimeSeries[ARIMA_Fitted_Or_Forecast])", "0.00"),
            ("TS Moving Avg 3Y", "AVERAGE(ML_05_TimeSeries[Moving_Avg_3Y])", "0.00"),
            ("TS Validation MAPE (%)", "AVERAGE(ML_05_TimeSeries[Validation_MAPE_Pct])", "0.00"),
        ]),
        "ML_06_PCA": (ROOT / "output" / "ml_results" / "06_pca_results.csv", [
            ("PCA Variance Explained 2PC (%)", "MAX(ML_06_PCA[Cumulative_Var_2PC_Pct])", "0.00"),
            ("PCA Avg PC1", "AVERAGE(ML_06_PCA[PC1])", "0.00"),
            ("PCA Avg PC2", "AVERAGE(ML_06_PCA[PC2])", "0.00"),
        ]),
        "ML_07_Anomalies": (ROOT / "output" / "ml_results" / "07_anomalies_results.csv", [
            ("Anomalies Total Flagged", "CALCULATE(COUNTROWS(ML_07_Anomalies), ML_07_Anomalies[Is_Anomaly_Any] = 1)", "#,##0"),
            ("Anomalies IsoForest Count", "CALCULATE(COUNTROWS(ML_07_Anomalies), ML_07_Anomalies[Is_Anomaly_IsoForest] = 1)", "#,##0"),
            ("Anomalies Statistical Count", "CALCULATE(COUNTROWS(ML_07_Anomalies), ML_07_Anomalies[Is_Anomaly_Stat] = 1)", "#,##0"),
            ("Anomaly Rate (%)", "DIVIDE([Anomalies Total Flagged], COUNTROWS(ML_07_Anomalies), 0)", "0.00%"),
        ]),
        "ML_08_NeuralNet": (ROOT / "output" / "ml_results" / "08_neural_network_results.csv", [
            ("MLP Final Test Accuracy", "CALCULATE(MAX(ML_08_NeuralNet[Test_Accuracy]), ML_08_NeuralNet[Epoch] = 50)", "0.00%"),
            ("MLP Overfit Gap", "CALCULATE(MAX(ML_08_NeuralNet[Overfit_Gap]), ML_08_NeuralNet[Epoch] = 50)", "0.0000"),
            ("MLP Train Accuracy", "AVERAGE(ML_08_NeuralNet[Train_Accuracy])", "0.00%"),
            ("MLP Test Accuracy", "AVERAGE(ML_08_NeuralNet[Test_Accuracy])", "0.00%"),
        ]),
        "Strat_Action_Plan": (ROOT / "data" / "processed" / "strategic_plan_kz.csv", [
            ("Strat Initiatives Count", "COUNTROWS(Strat_Action_Plan)", "0"),
            ("Solver 5G Budget ($M)", "500", "$#,##0"),
        ]),
        "ML_09_NaiveBayes": (ROOT / "output" / "ml_results" / "09_naive_bayes_results.csv", [
            ("NB Overall Accuracy", 'CALCULATE(MAX(ML_09_NaiveBayes[Accuracy]), ML_09_NaiveBayes[Class_Label] = "OVERALL_WEIGHTED")', "0.00%"),
        ]),
        "ML_10_kNN": (ROOT / "output" / "ml_results" / "10_knn_comparison.csv", [
            ("kNN Optimal k", "CALCULATE(MAX(ML_10_kNN[k]), ML_10_kNN[Is_Optimal] = 1)", "0"),
            ("kNN Best Accuracy", "MAX(ML_10_kNN[Accuracy])", "0.00%"),
            ("kNN Accuracy", "AVERAGE(ML_10_kNN[Accuracy])", "0.00%"),
            ("kNN F1", "AVERAGE(ML_10_kNN[F1_Weighted])", "0.00%"),
        ]),
    }

    for name, (p, ms) in ml_tables.items():
        make_csv_table_tmdl(name, p, measures=ms)

    # Relationships (Star Schema)
    rels = [
        ("Fact_Mobile_Usage", "Country_Code", "Dim_Country", "Country_Code"),
        ("Fact_Mobile_Usage", "Year", "Dim_Calendar", "Year"),
        ("Fact_Mobile_Usage", "Region", "Dim_Region", "Region"),
        ("Fact_Group_By", "Region", "Dim_Region", "Region"),
        ("Fact_Group_By", "Year", "Dim_Calendar", "Year"),
        ("ML_01_Regression", "Country_Code", "Dim_Country", "Country_Code"),
        ("ML_01_Regression", "Year", "Dim_Calendar", "Year"),
        ("ML_02_Clustering", "Country_Code", "Dim_Country", "Country_Code"),
        ("ML_05_TimeSeries", "Year", "Dim_Calendar", "Year"),
        ("ML_06_PCA", "Country_Code", "Dim_Country", "Country_Code"),
        ("ML_06_PCA", "Year", "Dim_Calendar", "Year"),
        ("ML_07_Anomalies", "Country_Code", "Dim_Country", "Country_Code"),
        ("ML_07_Anomalies", "Year", "Dim_Calendar", "Year"),
    ]
    rel_lines = []
    for ft, fc, tt, tc in rels:
        rel_lines.append(f"relationship {uuid.uuid4()}")
        rel_lines.append(f"\tfromColumn: {ft}.{fc}")
        rel_lines.append(f"\ttoColumn: {tt}.{tc}")
        rel_lines.append("")
    (DEF_DIR / "relationships.tmdl").write_text("\n".join(rel_lines), encoding="utf-8")

    # database.tmdl & model.tmdl
    (DEF_DIR / "database.tmdl").write_text("database\n\tcompatibilityLevel: 1600\n", encoding="utf-8")
    all_tables = ["Dim_Calendar", "Dim_Country", "Dim_Region", "Fact_Mobile_Usage", "Fact_Group_By"] + list(ml_tables.keys())
    model_tmdl = [
        "model Model",
        "\tculture: en-US",
        "\tdefaultPowerBIDataSourceVersion: powerBI_V3",
        "\tsourceQueryCulture: en-US",
        "\tdataAccessOptions",
        "\t\tlegacyRedirects",
        "\t\treturnErrorValuesAsNull",
        "",
    ] + [f"ref table {t}" for t in all_tables]
    (DEF_DIR / "model.tmdl").write_text("\n".join(model_tmdl), encoding="utf-8")

    (SM_DIR / "definition.pbism").write_text(json.dumps({"version": "4.0", "settings": {}}, indent=2), encoding="utf-8")
    (SM_DIR / ".platform").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "SemanticModel", "displayName": "MobileInternetDashboard"},
        "config": {"version": "2.0", "logicalId": "11111111-1111-1111-1111-111111111111"}
    }, indent=2), encoding="utf-8")


# ========================================================================================
# Генерация 10-страничного отчета Power BI (report.json)
# ========================================================================================
def col_ref(entity, prop):
    return {"Column": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}}


def meas_ref(entity, prop):
    return {"Measure": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}}


def make_visual(x, y, w, h, z, vtype, title, projections, select_items, order_by=None):
    # select_items: list of (query_ref, expr, name)
    proto = {
        "Version": 2,
        "From": [],
        "Select": [],
    }
    entities = []
    for qref, expr in select_items:
        ent = list(expr.values())[0]["Expression"]["SourceRef"]["Entity"]
        if ent not in entities:
            entities.append(ent)
        proto["Select"].append({**expr, "Name": qref})
    proto["From"] = [{"Name": e[0].lower() + str(i), "Entity": e, "Type": 0} for i, e in enumerate(entities)]
    # Fix SourceRef to use alias or Entity
    alias_map = {e: e[0].lower() + str(i) for i, e in enumerate(entities)}
    for s in proto["Select"]:
        inner = list(s.values())[0]
        if isinstance(inner, dict) and "Expression" in inner:
            ent = inner["Expression"]["SourceRef"]["Entity"]
            inner["Expression"]["SourceRef"] = {"Source": alias_map[ent]}

    if order_by:
        proto["OrderBy"] = order_by

    cfg = {
        "name": uuid.uuid4().hex[:20],
        "layouts": [{"id": 0, "position": {"x": x, "y": y, "z": z, "width": w, "height": h, "tabOrder": z}}],
        "singleVisual": {
            "visualType": vtype,
            "projections": projections,
            "prototypeQuery": proto,
            "drillFilterOtherVisuals": True,
            "vcObjects": {
                "title": [{"properties": {"show": {"expr": {"Literal": {"Value": "true"}}},
                                          "text": {"expr": {"Literal": {"Value": f"'{title}'"}}}}}]
            },
        },
    }
    return {
        "x": x, "y": y, "z": z, "width": w, "height": h,
        "config": json.dumps(cfg),
        "filters": "[]",
    }


def card(x, y, z, title, entity, mname):
    q = f"{entity}.{mname}"
    return make_visual(x, y, 295, 125, z, "card", title,
                       {"Values": [{"queryRef": q}]}, [(q, meas_ref(entity, mname))])


def build_report():
    pages = []

    # 1. Executive Overview (Қазақша)
    p1 = [
        card(20, 15, 0, "Жалпы трафик (ЭБ)", "Fact_Mobile_Usage", "Total Traffic (EB)"),
        card(330, 15, 1, "Орташа трафик (ГБ/ай)", "Fact_Mobile_Usage", "Avg Traffic Per User (GB/mo)"),
        card(640, 15, 2, "Мобильді интернет қолданушылар (млн)", "Fact_Mobile_Usage", "Total Mobile Internet Users (Mln)"),
        card(950, 15, 3, "1 ГБ орташа бағасы ($)", "Fact_Mobile_Usage", "Global Avg Cost per 1GB ($)"),
        make_visual(20, 145, 610, 275, 4, "lineClusteredColumnComboChart", "Жаһандық трафик (ПБ) және 1 ГБ бағасы ($) 2006–2026",
                    {"Category": [{"queryRef": "Dim_Calendar.Year"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Total Traffic (PB)"}],
                     "Y2": [{"queryRef": "Fact_Mobile_Usage.Global Avg Cost per 1GB ($)"}]},
                    [("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("Fact_Mobile_Usage.Total Traffic (PB)", meas_ref("Fact_Mobile_Usage", "Total Traffic (PB)")),
                     ("Fact_Mobile_Usage.Global Avg Cost per 1GB ($)", meas_ref("Fact_Mobile_Usage", "Global Avg Cost per 1GB ($)"))]),
        make_visual(645, 145, 610, 275, 5, "stackedAreaChart", "Өңірлер бойынша мобильді деректер трафигі (ПБ)",
                    {"Category": [{"queryRef": "Dim_Calendar.Year"}],
                     "Series": [{"queryRef": "Dim_Region.Region"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Total Traffic (PB)"}]},
                    [("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("Dim_Region.Region", col_ref("Dim_Region", "Region")),
                     ("Fact_Mobile_Usage.Total Traffic (PB)", meas_ref("Fact_Mobile_Usage", "Total Traffic (PB)"))]),
        make_visual(20, 435, 1235, 265, 6, "clusteredBarChart", "Елдер бойынша жалпы мобильді трафик (ПБ)",
                    {"Category": [{"queryRef": "Dim_Country.Country_Name"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Total Traffic (PB)"}]},
                    [("Dim_Country.Country_Name", col_ref("Dim_Country", "Country_Name")),
                     ("Fact_Mobile_Usage.Total Traffic (PB)", meas_ref("Fact_Mobile_Usage", "Total Traffic (PB)"))]),
    ]
    pages.append(("01_Жалпы_шолу", p1))

    # 2. Kazakhstan & CIS
    p2 = [
        card(20, 15, 0, "Қазақстан трафигі (ПБ)", "Fact_Mobile_Usage", "KAZ Traffic (PB)"),
        card(330, 15, 1, "ҚР орташа трафигі (ГБ/ай)", "Fact_Mobile_Usage", "KAZ Avg Traffic (GB/mo)"),
        card(640, 15, 2, "ҚР 1 ГБ бағасы ($)", "Fact_Mobile_Usage", "KAZ Cost per 1GB ($)"),
        card(950, 15, 3, "ҚР ТМД трафигіндегі үлесі (%)", "Fact_Mobile_Usage", "KAZ Share in CIS Traffic (%)"),
        make_visual(20, 145, 610, 550, 4, "lineChart", "Қазақстан және әлемдік орташа трафик (ГБ/ай) 2006–2026",
                    {"Category": [{"queryRef": "Dim_Calendar.Year"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.KAZ Avg Traffic (GB/mo)"},
                           {"queryRef": "Fact_Mobile_Usage.Avg Traffic Per User (GB/mo)"}]},
                    [("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("Fact_Mobile_Usage.KAZ Avg Traffic (GB/mo)", meas_ref("Fact_Mobile_Usage", "KAZ Avg Traffic (GB/mo)")),
                     ("Fact_Mobile_Usage.Avg Traffic Per User (GB/mo)", meas_ref("Fact_Mobile_Usage", "Avg Traffic Per User (GB/mo)"))]),
        make_visual(645, 150, 610, 265, 5, "clusteredBarChart", "Табыс деңгейі бойынша трафик көлемі (ПБ)",
                    {"Category": [{"queryRef": "Dim_Country.Income_Group"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Total Traffic (PB)"}]},
                    [("Dim_Country.Income_Group", col_ref("Dim_Country", "Income_Group")),
                     ("Fact_Mobile_Usage.Total Traffic (PB)", meas_ref("Fact_Mobile_Usage", "Total Traffic (PB)"))]),
        make_visual(645, 425, 610, 270, 6, "lineChart", "Қазақстандағы 1 ГБ бағасы ($) динамикасы 2006–2026",
                    {"Category": [{"queryRef": "Dim_Calendar.Year"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.KAZ Cost per 1GB ($)"}]},
                    [("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("Fact_Mobile_Usage.KAZ Cost per 1GB ($)", meas_ref("Fact_Mobile_Usage", "KAZ Cost per 1GB ($)"))]),
    ]
    pages.append(("02_Қазақстан_ТМД", p2))

    # 3. Economic Drivers
    p3 = [
        card(20, 15, 0, "Жан басына ЖІӨ ($)", "Fact_Mobile_Usage", "Avg GDP per Capita ($)"),
        card(330, 15, 1, "Интернетке қолжетімділік (%)", "Fact_Mobile_Usage", "Avg Internet Penetration (%)"),
        card(640, 15, 2, "Смартфонмен қамтылу (%)", "Fact_Mobile_Usage", "Avg Smartphone Penetration (%)"),
        card(950, 15, 3, "Жүктеу жылдамдығы (Мбит/с)", "Fact_Mobile_Usage", "Avg Download Speed (Mbps)"),
        make_visual(20, 145, 610, 550, 4, "scatterChart", "ЖІӨ мен орташа трафик (ГБ/ай) тәуелділігі",
                    {"Category": [{"queryRef": "Dim_Country.Country_Name"}],
                     "Series": [{"queryRef": "Dim_Region.Region"}],
                     "X": [{"queryRef": "Fact_Mobile_Usage.Avg GDP per Capita ($)"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Avg Traffic Per User (GB/mo)"}]},
                    [("Dim_Country.Country_Name", col_ref("Dim_Country", "Country_Name")),
                     ("Dim_Region.Region", col_ref("Dim_Region", "Region")),
                     ("Fact_Mobile_Usage.Avg GDP per Capita ($)", meas_ref("Fact_Mobile_Usage", "Avg GDP per Capita ($)")),
                     ("Fact_Mobile_Usage.Avg Traffic Per User (GB/mo)", meas_ref("Fact_Mobile_Usage", "Avg Traffic Per User (GB/mo)"))]),
        make_visual(645, 150, 610, 265, 5, "clusteredColumnChart", "Өңірлер бойынша интернет және смартфонмен қамтылу (%)",
                    {"Category": [{"queryRef": "Dim_Region.Region"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Avg Internet Penetration (%)"},
                           {"queryRef": "Fact_Mobile_Usage.Avg Smartphone Penetration (%)"}]},
                    [("Dim_Region.Region", col_ref("Dim_Region", "Region")),
                     ("Fact_Mobile_Usage.Avg Internet Penetration (%)", meas_ref("Fact_Mobile_Usage", "Avg Internet Penetration (%)")),
                     ("Fact_Mobile_Usage.Avg Smartphone Penetration (%)", meas_ref("Fact_Mobile_Usage", "Avg Smartphone Penetration (%)"))]),
        make_visual(645, 425, 610, 270, 6, "tableEx", "Өңірлер бойынша экономикалық және трафик көрсеткіштері",
                    {"Values": [{"queryRef": "Dim_Region.Region"},
                                {"queryRef": "Fact_Mobile_Usage.Total Traffic (PB)"},
                                {"queryRef": "Fact_Mobile_Usage.Avg Traffic Per User (GB/mo)"},
                                {"queryRef": "Fact_Mobile_Usage.Avg GDP per Capita ($)"}]},
                    [("Dim_Region.Region", col_ref("Dim_Region", "Region")),
                     ("Fact_Mobile_Usage.Total Traffic (PB)", meas_ref("Fact_Mobile_Usage", "Total Traffic (PB)")),
                     ("Fact_Mobile_Usage.Avg Traffic Per User (GB/mo)", meas_ref("Fact_Mobile_Usage", "Avg Traffic Per User (GB/mo)")),
                     ("Fact_Mobile_Usage.Avg GDP per Capita ($)", meas_ref("Fact_Mobile_Usage", "Avg GDP per Capita ($)"))]),
    ]
    pages.append(("03_Экономикалық_факторлар", p3))

    # 4. Networks & Tariffs
    p4 = [
        card(20, 15, 0, "3G қамтуы (%)", "Fact_Mobile_Usage", "Avg 3G Coverage (%)"),
        card(330, 15, 1, "4G қамтуы (%)", "Fact_Mobile_Usage", "Avg 4G Coverage (%)"),
        card(640, 15, 2, "5G қамтуы (%)", "Fact_Mobile_Usage", "Avg 5G Coverage (%)"),
        card(950, 15, 3, "5G бар елдер саны", "Fact_Mobile_Usage", "Countries With 5G Count"),
        make_visual(20, 145, 610, 550, 4, "lineChart", "3G / 4G / 5G желілерінің таралу S-қисықтары (2006–2026)",
                    {"Category": [{"queryRef": "Dim_Calendar.Year"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Avg 3G Coverage (%)"},
                           {"queryRef": "Fact_Mobile_Usage.Avg 4G Coverage (%)"},
                           {"queryRef": "Fact_Mobile_Usage.Avg 5G Coverage (%)"}]},
                    [("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("Fact_Mobile_Usage.Avg 3G Coverage (%)", meas_ref("Fact_Mobile_Usage", "Avg 3G Coverage (%)")),
                     ("Fact_Mobile_Usage.Avg 4G Coverage (%)", meas_ref("Fact_Mobile_Usage", "Avg 4G Coverage (%)")),
                     ("Fact_Mobile_Usage.Avg 5G Coverage (%)", meas_ref("Fact_Mobile_Usage", "Avg 5G Coverage (%)"))]),
        make_visual(645, 150, 610, 265, 5, "donutChart", "Тұтыну деңгейі (Consumption Tier) бойынша трафик үлесі",
                    {"Category": [{"queryRef": "Fact_Mobile_Usage.Consumption_Tier"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Total Traffic (PB)"}]},
                    [("Fact_Mobile_Usage.Consumption_Tier", col_ref("Fact_Mobile_Usage", "Consumption_Tier")),
                     ("Fact_Mobile_Usage.Total Traffic (PB)", meas_ref("Fact_Mobile_Usage", "Total Traffic (PB)"))]),
        make_visual(645, 425, 610, 270, 6, "clusteredColumnChart", "Тарифтік пакеттер бойынша трафик көлемі (ПБ)",
                    {"Category": [{"queryRef": "Fact_Mobile_Usage.Tariff_Package"}],
                     "Series": [{"queryRef": "Fact_Mobile_Usage.Tariff_Type"}],
                     "Y": [{"queryRef": "Fact_Mobile_Usage.Total Traffic (PB)"}]},
                    [("Fact_Mobile_Usage.Tariff_Package", col_ref("Fact_Mobile_Usage", "Tariff_Package")),
                     ("Fact_Mobile_Usage.Tariff_Type", col_ref("Fact_Mobile_Usage", "Tariff_Type")),
                     ("Fact_Mobile_Usage.Total Traffic (PB)", meas_ref("Fact_Mobile_Usage", "Total Traffic (PB)"))]),
    ]
    pages.append(("04_Желілер_Тарифтер", p4))

    # 5. ML Regression & Neural Net
    p5 = [
        card(20, 15, 0, "Үздік регрессия R2 (ПБ)", "ML_01_Regression", "Reg Best R2 Score"),
        card(330, 15, 1, "Үздік регрессия R2 (Log)", "ML_01_Regression", "Reg Best R2 Log Score"),
        card(640, 15, 2, "MLP тест дәлдігі", "ML_08_NeuralNet", "MLP Final Test Accuracy"),
        card(950, 15, 3, "MLP артық үйрену алшақтығы", "ML_08_NeuralNet", "MLP Overfit Gap"),
        make_visual(20, 145, 610, 550, 4, "clusteredColumnChart", "Регрессия модельдерін салыстыру (R2 ПБ және R2 Log)",
                    {"Category": [{"queryRef": "ML_01_Regression.Model"}],
                     "Y": [{"queryRef": "ML_01_Regression.Reg R2 (PB)"},
                           {"queryRef": "ML_01_Regression.Reg R2 (Log)"}]},
                    [("ML_01_Regression.Model", col_ref("ML_01_Regression", "Model")),
                     ("ML_01_Regression.Reg R2 (PB)", meas_ref("ML_01_Regression", "Reg R2 (PB)")),
                     ("ML_01_Regression.Reg R2 (Log)", meas_ref("ML_01_Regression", "Reg R2 (Log)"))]),
        make_visual(645, 145, 610, 550, 5, "lineChart", "MLP нейрондық желісі: дәуірлер бойынша Train және Test дәлдігі",
                    {"Category": [{"queryRef": "ML_08_NeuralNet.Epoch"}],
                     "Y": [{"queryRef": "ML_08_NeuralNet.MLP Train Accuracy"},
                           {"queryRef": "ML_08_NeuralNet.MLP Test Accuracy"}]},
                    [("ML_08_NeuralNet.Epoch", col_ref("ML_08_NeuralNet", "Epoch")),
                     ("ML_08_NeuralNet.MLP Train Accuracy", meas_ref("ML_08_NeuralNet", "MLP Train Accuracy")),
                     ("ML_08_NeuralNet.MLP Test Accuracy", meas_ref("ML_08_NeuralNet", "MLP Test Accuracy"))]),
    ]
    pages.append(("05_ML_Регрессия_NN", p5))

    # 6. ML Clustering & PCA
    p6 = [
        card(20, 15, 0, "K-Means Silhouette көрсеткіші", "ML_02_Clustering", "Cluster Silhouette Score"),
        card(330, 15, 1, "Кластерленген елдер саны", "ML_02_Clustering", "Cluster Countries Count"),
        card(640, 15, 2, "PCA түсіндірілген дисперсия (%)", "ML_06_PCA", "PCA Variance Explained 2PC (%)"),
        card(950, 15, 3, "Кластер орташа ГБ/ай", "ML_02_Clustering", "Cluster Avg Traffic (GB/mo)"),
        make_visual(20, 145, 610, 550, 4, "scatterChart", "PCA 2D проекциясы (PC1 және PC2)",
                    {"Category": [{"queryRef": "ML_06_PCA.Country_Code"}],
                     "Series": [{"queryRef": "ML_06_PCA.Consumption_Tier"}],
                     "X": [{"queryRef": "ML_06_PCA.PCA Avg PC1"}],
                     "Y": [{"queryRef": "ML_06_PCA.PCA Avg PC2"}]},
                    [("ML_06_PCA.Country_Code", col_ref("ML_06_PCA", "Country_Code")),
                     ("ML_06_PCA.Consumption_Tier", col_ref("ML_06_PCA", "Consumption_Tier")),
                     ("ML_06_PCA.PCA Avg PC1", meas_ref("ML_06_PCA", "PCA Avg PC1")),
                     ("ML_06_PCA.PCA Avg PC2", meas_ref("ML_06_PCA", "PCA Avg PC2"))]),
        make_visual(645, 145, 610, 550, 5, "tableEx", "K-Means елдер кластерлерінің профильдері (2024)",
                    {"Values": [{"queryRef": "ML_02_Clustering.Cluster_Name"},
                                {"queryRef": "ML_02_Clustering.Cluster Countries Count"},
                                {"queryRef": "ML_02_Clustering.Cluster Avg Traffic (GB/mo)"}]},
                    [("ML_02_Clustering.Cluster_Name", col_ref("ML_02_Clustering", "Cluster_Name")),
                     ("ML_02_Clustering.Cluster Countries Count", meas_ref("ML_02_Clustering", "Cluster Countries Count")),
                     ("ML_02_Clustering.Cluster Avg Traffic (GB/mo)", meas_ref("ML_02_Clustering", "Cluster Avg Traffic (GB/mo)"))]),
    ]
    pages.append(("06_ML_Кластерлеу_PCA", p6))

    # 7. ML Classification, Naive Bayes & k-NN
    p7 = [
        card(20, 15, 0, "Үздік классификация дәлдігі", "ML_03_Classification", "Clf Best Accuracy"),
        card(330, 15, 1, "Naive Bayes дәлдігі", "ML_09_NaiveBayes", "NB Overall Accuracy"),
        card(640, 15, 2, "k-NN оңтайлы k мәні", "ML_10_kNN", "kNN Optimal k"),
        card(950, 15, 3, "k-NN үздік дәлдігі", "ML_10_kNN", "kNN Best Accuracy"),
        make_visual(20, 145, 610, 270, 4, "clusteredBarChart", "Классификация: Decision Tree және Logistic Regression",
                    {"Category": [{"queryRef": "ML_03_Classification.Model"}],
                     "Y": [{"queryRef": "ML_03_Classification.Clf Accuracy"},
                           {"queryRef": "ML_03_Classification.Clf F1"}]},
                    [("ML_03_Classification.Model", col_ref("ML_03_Classification", "Model")),
                     ("ML_03_Classification.Clf Accuracy", meas_ref("ML_03_Classification", "Clf Accuracy")),
                     ("ML_03_Classification.Clf F1", meas_ref("ML_03_Classification", "Clf F1"))]),
        make_visual(20, 425, 610, 270, 5, "lineChart", "k-NN параметрін таңдау (k = 3, 5, 7, 9)",
                    {"Category": [{"queryRef": "ML_10_kNN.k"}],
                     "Y": [{"queryRef": "ML_10_kNN.kNN Accuracy"},
                           {"queryRef": "ML_10_kNN.kNN F1"}]},
                    [("ML_10_kNN.k", col_ref("ML_10_kNN", "k")),
                     ("ML_10_kNN.kNN Accuracy", meas_ref("ML_10_kNN", "kNN Accuracy")),
                     ("ML_10_kNN.kNN F1", meas_ref("ML_10_kNN", "kNN F1"))]),
        make_visual(645, 145, 610, 550, 6, "pivotTable", "Қателер матрицасы (Confusion Matrix)",
                    {"Rows": [{"queryRef": "ML_03_ConfusionMatrix.Actual_Class"}],
                     "Columns": [{"queryRef": "ML_03_ConfusionMatrix.Predicted_Class"}],
                     "Values": [{"queryRef": "ML_03_ConfusionMatrix.CM Total Predictions"}]},
                    [("ML_03_ConfusionMatrix.Actual_Class", col_ref("ML_03_ConfusionMatrix", "Actual_Class")),
                     ("ML_03_ConfusionMatrix.Predicted_Class", col_ref("ML_03_ConfusionMatrix", "Predicted_Class")),
                     ("ML_03_ConfusionMatrix.CM Total Predictions", meas_ref("ML_03_ConfusionMatrix", "CM Total Predictions"))]),
    ]
    pages.append(("07_ML_Классификация_kNN", p7))

    # 8. ML Time Series Forecast 2006-2034
    p8 = [
        card(20, 15, 0, "Нақты трафик (ГБ/ай)", "ML_05_TimeSeries", "TS Actual GB"),
        card(330, 15, 1, "ETS болжамы (ГБ/ай)", "ML_05_TimeSeries", "TS ETS Forecast GB"),
        card(640, 15, 2, "ARIMA болжамы (ГБ/ай)", "ML_05_TimeSeries", "TS ARIMA Forecast GB"),
        card(950, 15, 3, "Валидация MAPE (%)", "ML_05_TimeSeries", "TS Validation MAPE (%)"),
        make_visual(20, 145, 810, 550, 4, "lineChart", "Уақыттық қатар және 2027–2034 жж. болжамы (ETS және ARIMA)",
                    {"Category": [{"queryRef": "Dim_Calendar.Year"}],
                     "Y": [{"queryRef": "ML_05_TimeSeries.TS Actual GB"},
                           {"queryRef": "ML_05_TimeSeries.TS Moving Avg 3Y"},
                           {"queryRef": "ML_05_TimeSeries.TS ETS Forecast GB"},
                           {"queryRef": "ML_05_TimeSeries.TS ARIMA Forecast GB"}]},
                    [("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("ML_05_TimeSeries.TS Actual GB", meas_ref("ML_05_TimeSeries", "TS Actual GB")),
                     ("ML_05_TimeSeries.TS Moving Avg 3Y", meas_ref("ML_05_TimeSeries", "TS Moving Avg 3Y")),
                     ("ML_05_TimeSeries.TS ETS Forecast GB", meas_ref("ML_05_TimeSeries", "TS ETS Forecast GB")),
                     ("ML_05_TimeSeries.TS ARIMA Forecast GB", meas_ref("ML_05_TimeSeries", "TS ARIMA Forecast GB"))]),
        make_visual(845, 145, 410, 550, 5, "tableEx", "Болжам кестесі (Қазақстан және Әлем)",
                    {"Values": [{"queryRef": "ML_05_TimeSeries.Scope"},
                                {"queryRef": "Dim_Calendar.Year"},
                                {"queryRef": "ML_05_TimeSeries.TS ETS Forecast GB"},
                                {"queryRef": "ML_05_TimeSeries.TS ARIMA Forecast GB"}]},
                    [("ML_05_TimeSeries.Scope", col_ref("ML_05_TimeSeries", "Scope")),
                     ("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("ML_05_TimeSeries.TS ETS Forecast GB", meas_ref("ML_05_TimeSeries", "TS ETS Forecast GB")),
                     ("ML_05_TimeSeries.TS ARIMA Forecast GB", meas_ref("ML_05_TimeSeries", "TS ARIMA Forecast GB"))]),
    ]
    pages.append(("08_ML_Уақыттық_қатар_2034", p8))

    # 9. ML Anomaly Detection
    p9 = [
        card(20, 15, 0, "Табылған аномалиялар", "ML_07_Anomalies", "Anomalies Total Flagged"),
        card(330, 15, 1, "Isolation Forest саны", "ML_07_Anomalies", "Anomalies IsoForest Count"),
        card(640, 15, 2, "Статистикалық Z/IQR саны", "ML_07_Anomalies", "Anomalies Statistical Count"),
        card(950, 15, 3, "Аномалия үлесі (%)", "ML_07_Anomalies", "Anomaly Rate (%)"),
        make_visual(20, 145, 610, 550, 4, "clusteredColumnChart", "Жылдар бойынша аномалиялар (2020 ж. COVID-19 өсімі)",
                    {"Category": [{"queryRef": "Dim_Calendar.Year"}],
                     "Y": [{"queryRef": "ML_07_Anomalies.Anomalies IsoForest Count"},
                           {"queryRef": "ML_07_Anomalies.Anomalies Statistical Count"}]},
                    [("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("ML_07_Anomalies.Anomalies IsoForest Count", meas_ref("ML_07_Anomalies", "Anomalies IsoForest Count")),
                     ("ML_07_Anomalies.Anomalies Statistical Count", meas_ref("ML_07_Anomalies", "Anomalies Statistical Count"))]),
        make_visual(645, 150, 610, 265, 5, "donutChart", "Аномалия себептері бойынша үлестірім",
                    {"Category": [{"queryRef": "ML_07_Anomalies.Anomaly_Reason"}],
                     "Y": [{"queryRef": "ML_07_Anomalies.Anomalies Total Flagged"}]},
                    [("ML_07_Anomalies.Anomaly_Reason", col_ref("ML_07_Anomalies", "Anomaly_Reason")),
                     ("ML_07_Anomalies.Anomalies Total Flagged", meas_ref("ML_07_Anomalies", "Anomalies Total Flagged"))]),
        make_visual(645, 425, 610, 270, 6, "tableEx", "Анықталған аномалиялар және себептері",
                    {"Values": [{"queryRef": "ML_07_Anomalies.Country_Name"},
                                {"queryRef": "Dim_Calendar.Year"},
                                {"queryRef": "ML_07_Anomalies.Anomaly_Reason"}]},
                    [("ML_07_Anomalies.Country_Name", col_ref("ML_07_Anomalies", "Country_Name")),
                     ("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("ML_07_Anomalies.Anomaly_Reason", col_ref("ML_07_Anomalies", "Anomaly_Reason"))]),
    ]
    pages.append(("09_ML_Аномалиялар", p9))

    # 10. Association Rules & Benchmark
    p10 = [
        card(20, 15, 0, "Ассоциативті ережелер", "ML_04_AssociationRules", "Rules Total Count"),
        card(330, 15, 1, "Макс. Lift (Apriori)", "ML_04_AssociationRules", "Rules Max Lift"),
        card(640, 15, 2, "Орташа Confidence", "ML_04_AssociationRules", "Rules Avg Confidence"),
        card(950, 15, 3, "Салыстырылған модельдер", "ML_00_Benchmark", "Benchmark Models Count"),
        make_visual(20, 150, 610, 265, 4, "clusteredBarChart", "Үздік Apriori ережелері (Lift көрсеткіші)",
                    {"Category": [{"queryRef": "ML_04_AssociationRules.Rule_Text"}],
                     "Y": [{"queryRef": "ML_04_AssociationRules.Rules Max Lift"}]},
                    [("ML_04_AssociationRules.Rule_Text", col_ref("ML_04_AssociationRules", "Rule_Text")),
                     ("ML_04_AssociationRules.Rules Max Lift", meas_ref("ML_04_AssociationRules", "Rules Max Lift"))]),
        make_visual(20, 425, 610, 270, 5, "tableEx", "Үздік Apriori ережелері (Support, Confidence, Lift)",
                    {"Values": [{"queryRef": "ML_04_AssociationRules.Rule_Text"},
                                {"queryRef": "ML_04_AssociationRules.Support"},
                                {"queryRef": "ML_04_AssociationRules.Confidence"},
                                {"queryRef": "ML_04_AssociationRules.Lift"}]},
                    [("ML_04_AssociationRules.Rule_Text", col_ref("ML_04_AssociationRules", "Rule_Text")),
                     ("ML_04_AssociationRules.Support", col_ref("ML_04_AssociationRules", "Support")),
                     ("ML_04_AssociationRules.Confidence", col_ref("ML_04_AssociationRules", "Confidence")),
                     ("ML_04_AssociationRules.Lift", col_ref("ML_04_AssociationRules", "Lift"))]),
        make_visual(645, 150, 610, 545, 6, "tableEx", "Барлық 10 ML әдісінің салыстырмалы бенчмаркі",
                    {"Values": [{"queryRef": "ML_00_Benchmark.Method_Group"},
                                {"queryRef": "ML_00_Benchmark.Model_Name"},
                                {"queryRef": "ML_00_Benchmark.Primary_Metric_Name"},
                                {"queryRef": "ML_00_Benchmark.Primary_Metric_Value"}]},
                    [("ML_00_Benchmark.Method_Group", col_ref("ML_00_Benchmark", "Method_Group")),
                     ("ML_00_Benchmark.Model_Name", col_ref("ML_00_Benchmark", "Model_Name")),
                     ("ML_00_Benchmark.Primary_Metric_Name", col_ref("ML_00_Benchmark", "Primary_Metric_Name")),
                     ("ML_00_Benchmark.Primary_Metric_Value", col_ref("ML_00_Benchmark", "Primary_Metric_Value"))]),
    ]
    pages.append(("10_ML_Ережелер_Бенчмарк", p10))

    # 11. Strategic Plan & Recommendations (Шешім және болашақ жоспары)
    p11 = [
        card(20, 15, 0, "Стратегиялық бағыттар саны", "Strat_Action_Plan", "Strat Initiatives Count"),
        card(330, 15, 1, "Solver 5G бюджеті ($ млн)", "Strat_Action_Plan", "Solver 5G Budget ($M)"),
        card(640, 15, 2, "ETS болжамы 2027–2034 (ГБ/ай)", "ML_05_TimeSeries", "TS ETS Forecast GB"),
        card(950, 15, 3, "ҚР трафигі (ПБ)", "Fact_Mobile_Usage", "KAZ Traffic (PB)"),
        make_visual(20, 150, 1235, 295, 4, "tableEx", "Болашаққа арналған стратегиялық шешімдер жоспары (2026–2034 жж.)",
                    {"Values": [{"queryRef": "Strat_Action_Plan.Бағыт"},
                                {"queryRef": "Strat_Action_Plan.Анықталған_мәселе_немесе_тәуекел"},
                                {"queryRef": "Strat_Action_Plan.Ұсынылатын_шешім_іс_шара"},
                                {"queryRef": "Strat_Action_Plan.Күтілетін_нәтиже_KPI"},
                                {"queryRef": "Strat_Action_Plan.Мерзім"},
                                {"queryRef": "Strat_Action_Plan.Басымдық"}]},
                    [("Strat_Action_Plan.Бағыт", col_ref("Strat_Action_Plan", "Бағыт")),
                     ("Strat_Action_Plan.Анықталған_мәселе_немесе_тәуекел", col_ref("Strat_Action_Plan", "Анықталған_мәселе_немесе_тәуекел")),
                     ("Strat_Action_Plan.Ұсынылатын_шешім_іс_шара", col_ref("Strat_Action_Plan", "Ұсынылатын_шешім_іс_шара")),
                     ("Strat_Action_Plan.Күтілетін_нәтиже_KPI", col_ref("Strat_Action_Plan", "Күтілетін_нәтиже_KPI")),
                     ("Strat_Action_Plan.Мерзім", col_ref("Strat_Action_Plan", "Мерзім")),
                     ("Strat_Action_Plan.Басымдық", col_ref("Strat_Action_Plan", "Басымдық"))]),
        make_visual(20, 455, 1235, 245, 5, "lineChart", "Стратегиялық болжам траекториясы: 2027–2034 жж. трафик өсімі (ГБ/ай)",
                    {"Category": [{"queryRef": "Dim_Calendar.Year"}],
                     "Y": [{"queryRef": "ML_05_TimeSeries.TS ETS Forecast GB"},
                           {"queryRef": "ML_05_TimeSeries.TS ARIMA Forecast GB"}]},
                    [("Dim_Calendar.Year", col_ref("Dim_Calendar", "Year")),
                     ("ML_05_TimeSeries.TS ETS Forecast GB", meas_ref("ML_05_TimeSeries", "TS ETS Forecast GB")),
                     ("ML_05_TimeSeries.TS ARIMA Forecast GB", meas_ref("ML_05_TimeSeries", "TS ARIMA Forecast GB"))]),
    ]
    pages.append(("11_Шешім_жоспары", p11))

    sections = []
    for idx, (disp_name, visuals) in enumerate(pages):
        sections.append({
            "displayName": disp_name,
            "displayOption": 1,
            "height": 720,
            "width": 1280,
            "name": f"ReportSection{idx+1:02d}",
            "ordinal": idx,
            "visualContainers": visuals,
            "config": "{}",
            "filters": "[]",
        })

    report = {
        "config": json.dumps({"version": "5.59", "themeCollection": {"baseTheme": {"name": "CY24SU06", "version": "5.59", "type": 2}}, "activeSectionIndex": 0}),
        "layoutOptimization": 0,
        "sections": sections,
    }
    (RPT_DIR / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    (RPT_DIR / "definition.pbir").write_text(json.dumps({
        "version": "4.0",
        "datasetReference": {"byPath": {"path": "../MobileInternetDashboard.SemanticModel"}}
    }, indent=2), encoding="utf-8")
    (RPT_DIR / ".platform").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "Report", "displayName": "MobileInternetDashboard"},
        "config": {"version": "2.0", "logicalId": "22222222-2222-2222-2222-222222222222"}
    }, indent=2), encoding="utf-8")


def main():
    build_semantic_model()
    build_report()
    pbip = {
        "version": "1.0",
        "artifacts": [{"report": {"path": "MobileInternetDashboard.Report"}}],
        "settings": {"enableAutoRecovery": True},
    }
    pbip_path = PBIP_DIR / "MobileInternetDashboard.pbip"
    pbip_path.write_text(json.dumps(pbip, indent=2), encoding="utf-8")
    print(f"Generated Power BI Project (.pbip) -> {pbip_path}")


if __name__ == "__main__":
    main()
