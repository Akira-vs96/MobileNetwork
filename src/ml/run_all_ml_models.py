# -*- coding: utf-8 -*-
"""
ЭТАП 4. Комплексный ML-пайплайн (10 обязательных методов Data Mining & ML)
Курсовой проект: «Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау» (2006–2026)

Читает данные из Apache Cassandra (mobile_analytics.mobile_usage_ts) или CSV-резерва,
выполняет все 10 методов ML, записывает результаты обратно в Apache Cassandra
и экспортирует итоговые CSV в /output/ml_results/*.csv для Power BI.
"""
import os
import warnings
from pathlib import Path

import numpy as np
import pandas as pd
try:
    from cassandra.cluster import Cluster
    from cassandra.query import BatchStatement, ConsistencyLevel
    HAS_CASSANDRA = True
except ImportError:
    HAS_CASSANDRA = False
from mlxtend.frequent_patterns import apriori, association_rules
from sklearn.cluster import KMeans
from sklearn.decomposition import PCA
from sklearn.ensemble import IsolationForest, RandomForestRegressor
from sklearn.linear_model import LinearRegression, LogisticRegression, Ridge
from sklearn.metrics import (
    accuracy_score,
    confusion_matrix,
    f1_score,
    mean_absolute_error,
    mean_squared_error,
    precision_score,
    r2_score,
    recall_score,
    silhouette_score,
)
from sklearn.exceptions import ConvergenceWarning
from sklearn.model_selection import train_test_split
from sklearn.naive_bayes import GaussianNB
from sklearn.neighbors import KNeighborsClassifier
from sklearn.neural_network import MLPClassifier, MLPRegressor
from sklearn.preprocessing import LabelEncoder, StandardScaler
from sklearn.tree import DecisionTreeClassifier
from statsmodels.tsa.arima.model import ARIMA
from statsmodels.tsa.holtwinters import ExponentialSmoothing

warnings.filterwarnings("ignore", category=ConvergenceWarning)
warnings.filterwarnings("ignore", category=UserWarning, module="statsmodels")

ROOT = Path(__file__).resolve().parents[2]
OUT_DIR = ROOT / "output" / "ml_results"
OUT_DIR.mkdir(parents=True, exist_ok=True)
CASSANDRA_HOSTS = os.getenv("CASSANDRA_HOSTS", "cassandra").split(",")
FALLBACK_CSV = ROOT / "data" / "processed" / "cassandra_mobile_usage_verified.csv"
MASTER_CSV = ROOT / "data" / "processed" / "clean_master_data.csv"


def load_data():
    """Загружает очищенные данные из Apache Cassandra (приоритетно) или CSV."""
    rename_map = {
        "country_code": "Country_Code",
        "year": "Year",
        "country_name": "Country_Name",
        "region": "Region",
        "income_group": "Income_Group",
        "is_cis": "Is_CIS",
        "population": "Population",
        "gdp_per_capita_usd": "GDP_per_capita_USD",
        "mobile_subs_per100": "Mobile_Subs_per100",
        "internet_users_pct": "Internet_Users_Pct",
        "fixed_broadband_per100": "Fixed_Broadband_per100",
        "urban_pop_pct": "Urban_Pop_Pct",
        "smartphone_penetration_pct": "Smartphone_Penetration_Pct",
        "cov_3g_pct": "3G_Coverage_Pct",
        "cov_4g_pct": "4G_Coverage_Pct",
        "cov_5g_pct": "5G_Coverage_Pct",
        "cov_4g_5g_pct": "4G_5G_Coverage_Pct",
        "avg_download_speed_mbps": "Avg_Download_Speed_Mbps",
        "cost_per_1gb_usd": "Cost_Per_1GB_USD",
        "mobile_internet_users_mln": "Mobile_Internet_Users_Mln",
        "avg_traffic_per_user_gb": "Avg_Traffic_Per_User_GB",
        "mobile_data_traffic_pb": "Mobile_Data_Traffic_PB",
        "yoy_traffic_growth_pct": "YoY_Traffic_Growth_Pct",
        "digital_readiness_index": "Digital_Readiness_Index",
        "consumption_tier": "Consumption_Tier",
        "dominant_network": "Dominant_Network",
        "tariff_type": "Tariff_Type",
        "tariff_package": "Tariff_Package",
    }

    if HAS_CASSANDRA:
        try:
            cluster = Cluster(CASSANDRA_HOSTS, port=9042)
            session = cluster.connect("mobile_analytics")
            rows = session.execute("SELECT * FROM mobile_usage_ts")
            df = pd.DataFrame(list(rows))
            cluster.shutdown()
            if len(df) > 0:
                print(f"[DATA] Loaded {len(df)} rows from Apache Cassandra (mobile_analytics.mobile_usage_ts)")
                df = df.rename(columns=rename_map)
                return df.sort_values(["Country_Code", "Year"]).reset_index(drop=True)
        except Exception as e:
            print(f"[WARN] Cassandra read failed ({e}), using CSV fallback.")

    path = FALLBACK_CSV if FALLBACK_CSV.exists() else MASTER_CSV
    df = pd.read_csv(path).rename(columns=rename_map)
    df = df.sort_values(["Country_Code", "Year"]).reset_index(drop=True)
    if "YoY_Traffic_Growth_Pct" not in df.columns:
        prev = df.groupby("Country_Code")["Mobile_Data_Traffic_PB"].shift(1)
        df["YoY_Traffic_Growth_Pct"] = np.where((prev.notna()) & (prev > 0), ((df["Mobile_Data_Traffic_PB"] / prev) - 1.0) * 100.0, 0.0).round(2)
    print(f"[DATA] Loaded {len(df)} rows from {path.name}")
    return df


# ========================================================================================
# 1. REGRESSION: Прогноз Mobile_Data_Traffic_PB
# ========================================================================================
def run_regression(df, benchmarks):
    print("[ML 1/10] Regression (Linear, Ridge, Random Forest)...")
    feats = [
        "GDP_per_capita_USD", "Smartphone_Penetration_Pct", "4G_5G_Coverage_Pct",
        "Cost_Per_1GB_USD", "Internet_Users_Pct", "Population", "Mobile_Subs_per100", "Year"
    ]
    X = df[feats].copy()
    X["Log_Population"] = np.log1p(X.pop("Population"))
    X["Log_GDP"] = np.log1p(X["GDP_per_capita_USD"])
    y = df["Mobile_Data_Traffic_PB"].values
    y_log = np.log1p(y)

    idx = np.arange(len(df))
    tr_idx, te_idx = train_test_split(idx, test_size=0.2, random_state=42)

    scaler = StandardScaler()
    X_tr_s = scaler.fit_transform(X.iloc[tr_idx])
    X_te_s = scaler.transform(X.iloc[te_idx])
    X_all_s = scaler.transform(X)

    models = {
        "LinearRegression": (LinearRegression(), True),
        "Ridge": (Ridge(alpha=1.0, random_state=42), True),
        "RandomForestRegressor": (RandomForestRegressor(n_estimators=150, max_depth=14, random_state=42, n_jobs=-1), False),
    }

    rows = []
    for name, (mdl, use_scaled) in models.items():
        Xtr = X_tr_s if use_scaled else X.iloc[tr_idx].values
        Xte = X_te_s if use_scaled else X.iloc[te_idx].values
        Xal = X_all_s if use_scaled else X.values

        # Обучаем на log1p для устойчивости к многопорядковому разбросу трафика стран (от 0.001 до 300 000 ПБ)
        mdl.fit(Xtr, y_log[tr_idx])
        pred_te = np.expm1(np.clip(mdl.predict(Xte), 0, 15))
        pred_all = np.expm1(np.clip(mdl.predict(Xal), 0, 15))

        r2_orig = r2_score(y[te_idx], pred_te)
        r2_log = r2_score(y_log[te_idx], np.log1p(pred_te))
        mae = mean_absolute_error(y[te_idx], pred_te)
        rmse = np.sqrt(mean_squared_error(y[te_idx], pred_te))

        benchmarks.append({
            "Method_Group": "01_Regression",
            "Model_Name": name,
            "Target": "Mobile_Data_Traffic_PB",
            "Primary_Metric_Name": "R2_Score",
            "Primary_Metric_Value": round(r2_orig, 4),
            "Secondary_Metric_Name": "RMSE_PB",
            "Secondary_Metric_Value": round(rmse, 2),
            "Extra_Info": f"MAE={mae:.2f} PB; R2_log={r2_log:.4f}",
        })

        for i in te_idx:
            rows.append({
                "Country_Code": df.loc[i, "Country_Code"],
                "Country_Name": df.loc[i, "Country_Name"],
                "Region": df.loc[i, "Region"],
                "Year": int(df.loc[i, "Year"]),
                "Model": name,
                "Actual_Traffic_PB": round(float(y[i]), 4),
                "Predicted_Traffic_PB": round(float(pred_all[i]), 4),
                "Residual_PB": round(float(y[i] - pred_all[i]), 4),
                "R2_Test": round(r2_orig, 4),
                "R2_Log_Test": round(r2_log, 4),
                "MAE_Test": round(mae, 4),
                "RMSE_Test": round(rmse, 4),
            })

    out = pd.DataFrame(rows)
    out.to_csv(OUT_DIR / "01_regression_results.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# 2. CLUSTERING: K-Means кластеризация стран
# ========================================================================================
def run_clustering(df, benchmarks):
    print("[ML 2/10] Clustering (K-Means)...")
    snap = df[df["Year"] == 2024].copy().reset_index(drop=True)
    feats = [
        "Avg_Traffic_Per_User_GB", "GDP_per_capita_USD", "Internet_Users_Pct",
        "4G_5G_Coverage_Pct", "Cost_Per_1GB_USD", "Smartphone_Penetration_Pct"
    ]
    X = snap[feats].copy()
    X["GDP_per_capita_USD"] = np.log1p(X["GDP_per_capita_USD"])
    X_s = StandardScaler().fit_transform(X)

    best_k, best_sil, best_lbl = 4, -1.0, None
    sil_scores = {}
    for k in [2, 3, 4]:
        km = KMeans(n_clusters=k, n_init=20, random_state=42)
        lbl = km.fit_predict(X_s)
        sil = silhouette_score(X_s, lbl)
        sil_scores[k] = round(float(sil), 4)
        print(f"  K-Means k={k}: Silhouette={sil:.4f}")
        if k == 4:  # сохраняем k=4 для 4-уровневой сегментации рынка
            best_k, best_sil, best_lbl = k, sil, lbl

    snap["Cluster_ID"] = best_lbl
    # Упорядочим кластеры по среднему трафику (0 = низкий -> 3 = лидеры)
    order = snap.groupby("Cluster_ID")["Avg_Traffic_Per_User_GB"].mean().sort_values().index.tolist()
    remap = {old: new for new, old in enumerate(order)}
    snap["Cluster_ID"] = snap["Cluster_ID"].map(remap)

    names = {
        0: "Cluster 0: Emerging Mobile Markets",
        1: "Cluster 1: Developing 4G Markets",
        2: "Cluster 2: Mature High-Traffic Markets",
        3: "Cluster 3: Ultra-Digital 5G Leaders",
    }
    snap["Cluster_Name"] = snap["Cluster_ID"].map(names)
    snap["Silhouette_Score"] = round(best_sil, 4)

    benchmarks.append({
        "Method_Group": "02_Clustering",
        "Model_Name": f"KMeans (k={best_k})",
        "Target": "Country_Digital_Segments_2024",
        "Primary_Metric_Name": "Silhouette_Score",
        "Primary_Metric_Value": round(best_sil, 4),
        "Secondary_Metric_Name": "Num_Clusters",
        "Secondary_Metric_Value": best_k,
        "Extra_Info": f"Countries={len(snap)}; Sil(k=2)={sil_scores[2]:.4f}, Sil(k=3)={sil_scores[3]:.4f}, Sil(k=4)={sil_scores[4]:.4f}",
    })

    cols = [
        "Country_Code", "Country_Name", "Region", "Income_Group", "Year",
        "Cluster_ID", "Cluster_Name", "Silhouette_Score",
        "Avg_Traffic_Per_User_GB", "Mobile_Data_Traffic_PB", "GDP_per_capita_USD",
        "Internet_Users_Pct", "4G_5G_Coverage_Pct", "5G_Coverage_Pct",
        "Cost_Per_1GB_USD", "Smartphone_Penetration_Pct"
    ]
    out = snap[cols].sort_values(["Cluster_ID", "Avg_Traffic_Per_User_GB"], ascending=[False, False])
    out.to_csv(OUT_DIR / "02_clustering_results.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# 3. CLASSIFICATION: Decision Tree vs Logistic Regression
# ========================================================================================
def prepare_clf_data(df):
    feats = [
        "GDP_per_capita_USD", "Mobile_Subs_per100", "Internet_Users_Pct",
        "Smartphone_Penetration_Pct", "4G_5G_Coverage_Pct", "Cost_Per_1GB_USD",
        "Avg_Download_Speed_Mbps", "Urban_Pop_Pct", "Year"
    ]
    X = df[feats].copy()
    X["GDP_per_capita_USD"] = np.log1p(X["GDP_per_capita_USD"])
    le = LabelEncoder()
    le.fit(["Low", "Medium", "High", "Ultra-High"])
    y = le.transform(df["Consumption_Tier"])
    X_tr, X_te, y_tr, y_te = train_test_split(X, y, test_size=0.2, random_state=42, stratify=y)
    scaler = StandardScaler()
    X_tr_s = scaler.fit_transform(X_tr)
    X_te_s = scaler.transform(X_te)
    return X_tr, X_te, X_tr_s, X_te_s, y_tr, y_te, le


def run_classification(df, benchmarks):
    print("[ML 3/10] Classification (Decision Tree vs Logistic Regression)...")
    X_tr, X_te, X_tr_s, X_te_s, y_tr, y_te, le = prepare_clf_data(df)
    classes = list(le.classes_)

    models = {
        "DecisionTree": (DecisionTreeClassifier(max_depth=8, min_samples_leaf=10, random_state=42), X_tr.values, X_te.values),
        "LogisticRegression": (LogisticRegression(max_iter=1000, random_state=42), X_tr_s, X_te_s),
    }

    res_rows, cm_rows = [], []
    for name, (mdl, xtr, xte) in models.items():
        mdl.fit(xtr, y_tr)
        pred = mdl.predict(xte)
        acc = accuracy_score(y_te, pred)
        prec = precision_score(y_te, pred, average="weighted", zero_division=0)
        rec = recall_score(y_te, pred, average="weighted", zero_division=0)
        f1 = f1_score(y_te, pred, average="weighted", zero_division=0)

        res_rows.append({
            "Model": name,
            "Accuracy": round(acc, 4),
            "Precision_Weighted": round(prec, 4),
            "Recall_Weighted": round(rec, 4),
            "F1_Weighted": round(f1, 4),
            "Train_Size": len(y_tr),
            "Test_Size": len(y_te),
        })
        benchmarks.append({
            "Method_Group": "03_Classification",
            "Model_Name": name,
            "Target": "Consumption_Tier",
            "Primary_Metric_Name": "Accuracy",
            "Primary_Metric_Value": round(acc, 4),
            "Secondary_Metric_Name": "F1_Weighted",
            "Secondary_Metric_Value": round(f1, 4),
            "Extra_Info": f"Precision={prec:.4f}; Recall={rec:.4f}",
        })

        order_map = {"Low": 1, "Medium": 2, "High": 3, "Ultra-High": 4}
        cm = confusion_matrix(y_te, pred)
        for i, actual_lbl in enumerate(classes):
            for j, pred_lbl in enumerate(classes):
                cm_rows.append({
                    "Model": name,
                    "Actual_Class": actual_lbl,
                    "Actual_Order": order_map[actual_lbl],
                    "Predicted_Class": pred_lbl,
                    "Predicted_Order": order_map[pred_lbl],
                    "Count": int(cm[i, j]),
                })

    out_res = pd.DataFrame(res_rows)
    out_cm = pd.DataFrame(cm_rows)
    out_res.to_csv(OUT_DIR / "03_classification_results.csv", index=False, encoding="utf-8-sig")
    out_cm.to_csv(OUT_DIR / "03_confusion_matrix.csv", index=False, encoding="utf-8-sig")
    return out_res, out_cm


# ========================================================================================
# 4. ASSOCIATION RULES: Apriori
# ========================================================================================
def run_association_rules(df, benchmarks):
    print("[ML 4/10] Association Rules (Apriori)...")
    b = pd.DataFrame({
        "High_GDP": df["GDP_per_capita_USD"] >= df["GDP_per_capita_USD"].quantile(0.65),
        "Has_5G": df["5G_Coverage_Pct"] >= 10.0,
        "High_4G_Coverage": df["4G_Coverage_Pct"] >= 75.0,
        "Low_Cost_1GB": df["Cost_Per_1GB_USD"] <= 2.0,
        "UltraHigh_Traffic_User": df["Avg_Traffic_Per_User_GB"] >= 15.0,
        "High_Urbanization": df["Urban_Pop_Pct"] >= 70.0,
        "High_Smartphone": df["Smartphone_Penetration_Pct"] >= 65.0,
        "High_Download_Speed": df["Avg_Download_Speed_Mbps"] >= 25.0,
        "Postpaid_Tariff": df["Tariff_Type"] == "Postpaid",
    })

    freq = apriori(b, min_support=0.10, use_colnames=True)
    rules = association_rules(freq, metric="lift", min_threshold=1.15)
    rules = rules[
        (rules["confidence"] >= 0.60)
        & (rules["antecedents"].apply(len) <= 2)
        & (rules["consequents"].apply(len) <= 2)
    ].copy()

    rules["Antecedents"] = rules["antecedents"].apply(lambda s: " + ".join(sorted(list(s))))
    rules["Consequents"] = rules["consequents"].apply(lambda s: " + ".join(sorted(list(s))))
    rules["Rule_Text"] = rules["Antecedents"] + " => " + rules["Consequents"]
    rules["Rule_Len"] = rules["Rule_Text"].str.len()
    rules["Sup_R"] = rules["support"].round(4)
    rules["Conf_R"] = rules["confidence"].round(4)
    rules["Lift_R"] = rules["lift"].round(4)
    rules = (
        rules.sort_values(["lift", "confidence", "Rule_Len"], ascending=[False, False, True])
        .drop_duplicates(subset=["Sup_R", "Conf_R", "Lift_R"], keep="first")
        .head(15)
        .copy()
    )
    rules["Interpretation"] = rules.apply(
        lambda r: f"При наличии [{r['Antecedents']}] вероятность [{r['Consequents']}] равна {r['confidence']*100:.1f}% (Lift={r['lift']:.2f}x)",
        axis=1,
    )

    out = rules[[
        "Rule_Text", "Antecedents", "Consequents", "support", "confidence", "lift",
        "leverage", "conviction", "Interpretation"
    ]].rename(columns={
        "support": "Support", "confidence": "Confidence", "lift": "Lift",
        "leverage": "Leverage", "conviction": "Conviction"
    }).round(4).reset_index(drop=True)

    benchmarks.append({
        "Method_Group": "04_Association_Rules",
        "Model_Name": "Apriori (mlxtend)",
        "Target": "Digital_Feature_Cooccurrence",
        "Primary_Metric_Name": "Max_Lift",
        "Primary_Metric_Value": round(float(out["Lift"].max()), 4) if len(out) else 0.0,
        "Secondary_Metric_Name": "Rules_Count",
        "Secondary_Metric_Value": len(out),
        "Extra_Info": f"Avg_Confidence={out['Confidence'].mean():.3f}" if len(out) else "",
    })

    out.to_csv(OUT_DIR / "04_association_rules.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# 5. TIME SERIES: Тренд, MA, ARIMA и Exponential Smoothing (до 2034)
# ========================================================================================
def forecast_series(series, scope_name):
    s = series.sort_index()
    years = s.index.values
    ma3 = s.rolling(3).mean()

    # Holdout validation: train 2006-2022, test 2023-2026
    train_v = s.loc[:2022]
    test_v = s.loc[2023:2026]
    ets_v = ExponentialSmoothing(train_v.values, trend="add", damped_trend=True).fit(optimized=True)
    pred_v = ets_v.forecast(len(test_v))
    mape_ets = np.mean(np.abs((test_v.values - pred_v) / np.maximum(test_v.values, 1e-6))) * 100

    # Full fit 2006-2026 -> forecast 2027-2034 (8 periods)
    ets_full = ExponentialSmoothing(s.values, trend="add", damped_trend=True).fit(optimized=True)
    ets_fc = ets_full.forecast(8)

    try:
        arima_full = ARIMA(s.values, order=(1, 2, 1)).fit()
        arima_res = arima_full.get_forecast(8)
        arima_fc = arima_res.predicted_mean
        arima_ci = np.asarray(arima_res.conf_int(alpha=0.05))
        arima_in = arima_full.fittedvalues
    except Exception:
        arima_full = ARIMA(s.values, order=(1, 1, 0)).fit()
        arima_res = arima_full.get_forecast(8)
        arima_fc = arima_res.predicted_mean
        arima_ci = np.asarray(arima_res.conf_int(alpha=0.05))
        arima_in = arima_full.fittedvalues

    rows = []
    for i, y in enumerate(years):
        rows.append({
            "Scope": scope_name,
            "Year": int(y),
            "Record_Type": "Historical",
            "Actual_Avg_GB": round(float(s.iloc[i]), 4),
            "Moving_Avg_3Y": round(float(ma3.iloc[i]), 4) if pd.notna(ma3.iloc[i]) else None,
            "ETS_Fitted_Or_Forecast": round(float(ets_full.fittedvalues[i]), 4),
            "ARIMA_Fitted_Or_Forecast": round(float(arima_in[i]), 4),
            "ARIMA_CI_Lower": None,
            "ARIMA_CI_Upper": None,
            "Validation_MAPE_Pct": round(float(mape_ets), 2),
        })
    for step, y in enumerate(range(2027, 2035)):
        rows.append({
            "Scope": scope_name,
            "Year": int(y),
            "Record_Type": "Forecast",
            "Actual_Avg_GB": None,
            "Moving_Avg_3Y": None,
            "ETS_Fitted_Or_Forecast": round(float(max(0.0, ets_fc[step])), 4),
            "ARIMA_Fitted_Or_Forecast": round(float(max(0.0, arima_fc[step])), 4),
            "ARIMA_CI_Lower": round(float(max(0.0, arima_ci[step, 0])), 4),
            "ARIMA_CI_Upper": round(float(max(0.0, arima_ci[step, 1])), 4),
            "Validation_MAPE_Pct": round(float(mape_ets), 2),
        })
    return pd.DataFrame(rows), mape_ets


def run_time_series(df, benchmarks):
    print("[ML 5/10] Time Series (Holt-Winters ETS + ARIMA, 2006–2034)...")
    kz = df[df["Country_Code"] == "KAZ"].set_index("Year")["Avg_Traffic_Per_User_GB"]
    wld = df.groupby("Year")["Avg_Traffic_Per_User_GB"].mean()

    df_kz, mape_kz = forecast_series(kz, "Kazakhstan (KAZ)")
    df_wld, mape_wld = forecast_series(wld, "World Average")

    out = pd.concat([df_kz, df_wld], ignore_index=True)
    benchmarks.append({
        "Method_Group": "05_Time_Series",
        "Model_Name": "Holt-Winters ETS + ARIMA(1,2,1)",
        "Target": "Avg_Traffic_Per_User_GB (2027-2034)",
        "Primary_Metric_Name": "Validation_MAPE_KAZ_Pct",
        "Primary_Metric_Value": round(mape_kz, 2),
        "Secondary_Metric_Name": "Validation_MAPE_World_Pct",
        "Secondary_Metric_Value": round(mape_wld, 2),
        "Extra_Info": "Forecast horizon: 8 years (2027-2034)",
    })
    out.to_csv(OUT_DIR / "05_timeseries_forecast.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# 6. PCA: Снижение размерности (StandardScaler -> PC1, PC2)
# ========================================================================================
def run_pca(df, benchmarks):
    print("[ML 6/10] PCA (StandardScaler -> PC1, PC2)...")
    feats = [
        "GDP_per_capita_USD", "Mobile_Subs_per100", "Internet_Users_Pct",
        "Fixed_Broadband_per100", "Urban_Pop_Pct", "Smartphone_Penetration_Pct",
        "4G_5G_Coverage_Pct", "Cost_Per_1GB_USD", "Avg_Download_Speed_Mbps",
        "Avg_Traffic_Per_User_GB"
    ]
    X_s = StandardScaler().fit_transform(df[feats])
    pca = PCA(n_components=3, random_state=42)
    coords = pca.fit_transform(X_s)
    evr = pca.explained_variance_ratio_

    out = pd.DataFrame({
        "Country_Code": df["Country_Code"],
        "Country_Name": df["Country_Name"],
        "Region": df["Region"],
        "Year": df["Year"],
        "Consumption_Tier": df["Consumption_Tier"],
        "PC1": np.round(coords[:, 0], 4),
        "PC2": np.round(coords[:, 1], 4),
        "PC3": np.round(coords[:, 2], 4),
        "Explained_Var_PC1_Pct": round(float(evr[0] * 100), 2),
        "Explained_Var_PC2_Pct": round(float(evr[1] * 100), 2),
        "Cumulative_Var_2PC_Pct": round(float((evr[0] + evr[1]) * 100), 2),
    })

    benchmarks.append({
        "Method_Group": "06_PCA",
        "Model_Name": "PCA (2 Components)",
        "Target": "10D_Digital_Features",
        "Primary_Metric_Name": "Cumulative_Variance_Pct",
        "Primary_Metric_Value": round(float((evr[0] + evr[1]) * 100), 2),
        "Secondary_Metric_Name": "PC1_Variance_Pct",
        "Secondary_Metric_Value": round(float(evr[0] * 100), 2),
        "Extra_Info": f"PC2={evr[1]*100:.2f}%; PC3={evr[2]*100:.2f}%",
    })
    out.to_csv(OUT_DIR / "06_pca_results.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# 7. ANOMALY DETECTION: Z-score/IQR vs Isolation Forest
# ========================================================================================
def run_anomalies(df, benchmarks):
    print("[ML 7/10] Anomaly Detection (Z-score & IQR vs Isolation Forest)...")
    d = df.copy()
    # Z-score внутри каждого года для логарифма трафика и стоимости 1 ГБ
    d["Log_Avg_GB"] = np.log1p(d["Avg_Traffic_Per_User_GB"])
    d["Z_Score_Traffic"] = d.groupby("Year")["Log_Avg_GB"].transform(
        lambda s: (s - s.mean()) / (s.std() if s.std() > 0 else 1.0)
    )
    d["Z_Score_Cost"] = d.groupby("Year")["Cost_Per_1GB_USD"].transform(
        lambda s: (s - s.mean()) / (s.std() if s.std() > 0 else 1.0)
    )

    # Исключаем искусственное нулевое значение YoY для 2006 г. (нет предыдущего года)
    mask_yoy = d["Year"] > 2006
    yoy_valid = d.loc[mask_yoy, "YoY_Traffic_Growth_Pct"]
    yoy_mean, yoy_std = yoy_valid.mean(), yoy_valid.std()
    d["Z_Score_YoY"] = 0.0
    d.loc[mask_yoy, "Z_Score_YoY"] = (yoy_valid - yoy_mean) / (yoy_std if yoy_std > 0 else 1.0)

    q1 = yoy_valid.quantile(0.25)
    q3 = yoy_valid.quantile(0.75)
    iqr = q3 - q1
    d["Is_Anomaly_Stat"] = (
        (d["Z_Score_Traffic"].abs() > 2.4)
        | (mask_yoy & ((d["Z_Score_YoY"].abs() > 2.5) | (d["YoY_Traffic_Growth_Pct"] > q3 + 2.5 * iqr)))
    ).astype(int)

    iso = IsolationForest(contamination=0.04, random_state=42)
    iso_cols = ["Z_Score_Traffic", "Z_Score_YoY", "Z_Score_Cost", "4G_5G_Coverage_Pct"]
    d["IsoForest_Score"] = 0.0
    d["Is_Anomaly_IsoForest"] = 0
    iso_feats = d.loc[mask_yoy, iso_cols]
    iso.fit(iso_feats)
    d.loc[mask_yoy, "IsoForest_Score"] = np.round(iso.decision_function(iso_feats), 4)
    d.loc[mask_yoy, "Is_Anomaly_IsoForest"] = (iso.predict(iso_feats) == -1).astype(int)
    d["Is_Anomaly_Any"] = ((d["Is_Anomaly_Stat"] == 1) | (d["Is_Anomaly_IsoForest"] == 1)).astype(int)

    def explain(r):
        if r["Is_Anomaly_Any"] == 0:
            return "Normal"
        if r["Year"] == 2020 and r["YoY_Traffic_Growth_Pct"] > 45:
            return "COVID-19 lockdown surge"
        if r["YoY_Traffic_Growth_Pct"] > 120 and (r["4G_5G_Coverage_Pct"] >= 10 or r["Year"] >= 2012):
            return "4G/5G rollout surge"
        if r["YoY_Traffic_Growth_Pct"] > 120:
            return "Early-stage base-effect spike"
        if r["Z_Score_Traffic"] > 2.4:
            return "Extreme per-user traffic leader"
        return "Multi-feature outlier (Isolation Forest)"

    d["Anomaly_Reason"] = d.apply(explain, axis=1)

    n_stat = int(d["Is_Anomaly_Stat"].sum())
    n_iso = int(d["Is_Anomaly_IsoForest"].sum())
    n_both = int(((d["Is_Anomaly_Stat"] == 1) & (d["Is_Anomaly_IsoForest"] == 1)).sum())

    benchmarks.append({
        "Method_Group": "07_Anomaly_Detection",
        "Model_Name": "Z-Score/IQR vs IsolationForest",
        "Target": "Traffic_Outliers",
        "Primary_Metric_Name": "Anomalies_IsoForest",
        "Primary_Metric_Value": n_iso,
        "Secondary_Metric_Name": "Anomalies_Statistical",
        "Secondary_Metric_Value": n_stat,
        "Extra_Info": f"Overlap={n_both} rows; Unique={int(d['Is_Anomaly_Any'].sum())}",
    })

    cols = [
        "Country_Code", "Country_Name", "Region", "Year",
        "Avg_Traffic_Per_User_GB", "Mobile_Data_Traffic_PB", "YoY_Traffic_Growth_Pct",
        "Z_Score_Traffic", "Z_Score_YoY", "IsoForest_Score", "Is_Anomaly_Stat",
        "Is_Anomaly_IsoForest", "Is_Anomaly_Any", "Anomaly_Reason"
    ]
    out = d[cols].round(4)
    out.to_csv(OUT_DIR / "07_anomalies_results.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# 8. NEURAL NETWORKS: MLP (2 скрытых слоя) + кривая обучения по эпохам
# ========================================================================================
def run_neural_network(df, benchmarks):
    print("[ML 8/10] Neural Networks (MLPClassifier 64x32 + epoch curve)...")
    X_tr, X_te, X_tr_s, X_te_s, y_tr, y_te, le = prepare_clf_data(df)

    mlp = MLPClassifier(hidden_layer_sizes=(64, 32), max_iter=1, warm_start=True, random_state=42)
    classes_idx = np.unique(y_tr)
    rows = []
    for epoch in range(1, 51):
        mlp.fit(X_tr_s, y_tr) if epoch == 1 else mlp.partial_fit(X_tr_s, y_tr, classes=classes_idx)
        tr_acc = accuracy_score(y_tr, mlp.predict(X_tr_s))
        te_acc = accuracy_score(y_te, mlp.predict(X_te_s))
        te_f1 = f1_score(y_te, mlp.predict(X_te_s), average="weighted", zero_division=0)
        rows.append({
            "Epoch": epoch,
            "Model": "MLPClassifier (64, 32)",
            "Train_Accuracy": round(tr_acc, 4),
            "Test_Accuracy": round(te_acc, 4),
            "Overfit_Gap": round(tr_acc - te_acc, 4),
            "Test_F1_Weighted": round(te_f1, 4),
            "Loss": round(float(mlp.loss_), 4),
        })

    # Дополнительно MLPRegressor на log1p(Traffic_PB)
    feats_r = [
        "GDP_per_capita_USD", "Smartphone_Penetration_Pct", "4G_5G_Coverage_Pct",
        "Cost_Per_1GB_USD", "Internet_Users_Pct", "Population", "Mobile_Subs_per100", "Year"
    ]
    Xr = df[feats_r].copy()
    Xr["Population"] = np.log1p(Xr["Population"])
    Xr["GDP_per_capita_USD"] = np.log1p(Xr["GDP_per_capita_USD"])
    yr = np.log1p(df["Mobile_Data_Traffic_PB"].values)
    Xr_tr, Xr_te, yr_tr, yr_te = train_test_split(Xr, yr, test_size=0.2, random_state=42)
    sc_r = StandardScaler()
    mlpr = MLPRegressor(hidden_layer_sizes=(64, 32), max_iter=250, random_state=42)
    mlpr.fit(sc_r.fit_transform(Xr_tr), yr_tr)
    r2_mlpr = r2_score(yr_te, mlpr.predict(sc_r.transform(Xr_te)))

    last = rows[-1]
    benchmarks.append({
        "Method_Group": "08_Neural_Networks",
        "Model_Name": "MLPClassifier (64, 32)",
        "Target": "Consumption_Tier",
        "Primary_Metric_Name": "Test_Accuracy",
        "Primary_Metric_Value": last["Test_Accuracy"],
        "Secondary_Metric_Name": "Overfit_Gap",
        "Secondary_Metric_Value": last["Overfit_Gap"],
        "Extra_Info": f"Train={last['Train_Accuracy']}; MLPRegressor R2_log={r2_mlpr:.4f}",
    })

    out = pd.DataFrame(rows)
    out.to_csv(OUT_DIR / "08_neural_network_results.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# 9. NAIVE BAYES: GaussianNB vs DecisionTree
# ========================================================================================
def run_naive_bayes(df, benchmarks):
    print("[ML 9/10] Naive Bayes (GaussianNB)...")
    X_tr, X_te, X_tr_s, X_te_s, y_tr, y_te, le = prepare_clf_data(df)
    nb = GaussianNB()
    nb.fit(X_tr_s, y_tr)
    pred = nb.predict(X_te_s)
    proba = nb.predict_proba(X_te_s)

    acc = accuracy_score(y_te, pred)
    prec = precision_score(y_te, pred, average="weighted", zero_division=0)
    rec = recall_score(y_te, pred, average="weighted", zero_division=0)
    f1 = f1_score(y_te, pred, average="weighted", zero_division=0)

    # Поклассовые метрики
    p_cls = precision_score(y_te, pred, average=None, zero_division=0)
    r_cls = recall_score(y_te, pred, average=None, zero_division=0)
    f_cls = f1_score(y_te, pred, average=None, zero_division=0)

    order_map = {"OVERALL_WEIGHTED": 0, "Low": 1, "Medium": 2, "High": 3, "Ultra-High": 4}
    rows = [{
        "Class_Label": "OVERALL_WEIGHTED",
        "Class_Order": 0,
        "Model": "GaussianNB",
        "Accuracy": round(acc, 4),
        "Precision": round(prec, 4),
        "Recall": round(rec, 4),
        "F1_Score": round(f1, 4),
        "Avg_Predicted_Confidence": round(float(proba.max(axis=1).mean()), 4),
    }]
    for i, cls in enumerate(le.classes_):
        rows.append({
            "Class_Label": cls,
            "Class_Order": order_map[cls],
            "Model": "GaussianNB",
            "Accuracy": round(acc, 4),
            "Precision": round(float(p_cls[i]), 4),
            "Recall": round(float(r_cls[i]), 4),
            "F1_Score": round(float(f_cls[i]), 4),
            "Avg_Predicted_Confidence": round(float(proba[y_te == i, i].mean()), 4),
        })

    benchmarks.append({
        "Method_Group": "09_Naive_Bayes",
        "Model_Name": "GaussianNB",
        "Target": "Consumption_Tier",
        "Primary_Metric_Name": "Accuracy",
        "Primary_Metric_Value": round(acc, 4),
        "Secondary_Metric_Name": "F1_Weighted",
        "Secondary_Metric_Value": round(f1, 4),
        "Extra_Info": f"Precision={prec:.4f}; Recall={rec:.4f}",
    })

    out = pd.DataFrame(rows)
    out.to_csv(OUT_DIR / "09_naive_bayes_results.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# 10. k-NN: перебор k = 3, 5, 7, 9
# ========================================================================================
def run_knn(df, benchmarks):
    print("[ML 10/10] k-NN (k = 3, 5, 7, 9)...")
    X_tr, X_te, X_tr_s, X_te_s, y_tr, y_te, le = prepare_clf_data(df)
    rows = []
    best_k, best_acc, best_f1 = 3, -1.0, 0.0
    for k in [3, 5, 7, 9]:
        knn = KNeighborsClassifier(n_neighbors=k, weights="distance")
        knn.fit(X_tr_s, y_tr)
        pred = knn.predict(X_te_s)
        acc = accuracy_score(y_te, pred)
        prec = precision_score(y_te, pred, average="weighted", zero_division=0)
        rec = recall_score(y_te, pred, average="weighted", zero_division=0)
        f1 = f1_score(y_te, pred, average="weighted", zero_division=0)
        if acc > best_acc:
            best_k, best_acc, best_f1 = k, acc, f1
        rows.append({
            "k": k,
            "Model": f"k-NN (k={k})",
            "Accuracy": round(acc, 4),
            "Precision_Weighted": round(prec, 4),
            "Recall_Weighted": round(rec, 4),
            "F1_Weighted": round(f1, 4),
            "Is_Optimal": 0,
        })

    out = pd.DataFrame(rows)
    out.loc[out["k"] == best_k, "Is_Optimal"] = 1

    benchmarks.append({
        "Method_Group": "10_kNN",
        "Model_Name": f"k-NN (optimal k={best_k})",
        "Target": "Consumption_Tier",
        "Primary_Metric_Name": "Accuracy",
        "Primary_Metric_Value": round(best_acc, 4),
        "Secondary_Metric_Name": "F1_Weighted",
        "Secondary_Metric_Value": round(best_f1, 4),
        "Extra_Info": "Tested k in {3,5,7,9}",
    })

    out.to_csv(OUT_DIR / "10_knn_comparison.csv", index=False, encoding="utf-8-sig")
    return out


# ========================================================================================
# Запись итоговых таблиц в Apache Cassandra
# ========================================================================================
def write_ml_results_to_cassandra(tables_dict):
    if not HAS_CASSANDRA:
        print("[INFO] cassandra-driver not installed locally; skipping Cassandra write.")
        return
    print("[CASSANDRA] Writing all 11 ML result tables into mobile_analytics...")
    try:
        cluster = Cluster(CASSANDRA_HOSTS, port=9042)
        session = cluster.connect("mobile_analytics")

        for tbl_name, df in tables_dict.items():
            cql_tbl = f"ml_{tbl_name}"
            session.execute(f"DROP TABLE IF EXISTS {cql_tbl}")
            # Универсальная схема: row_id + колонки
            cols_def = ["row_id int PRIMARY KEY"]
            col_names = ["row_id"]
            for c in df.columns:
                safe_c = c.lower().replace(" ", "_").replace("-", "_")
                if safe_c[0].isdigit():
                    safe_c = "c_" + safe_c
                col_names.append(safe_c)
                if pd.api.types.is_integer_dtype(df[c]):
                    cols_def.append(f"{safe_c} bigint")
                elif pd.api.types.is_float_dtype(df[c]):
                    cols_def.append(f"{safe_c} double")
                else:
                    cols_def.append(f"{safe_c} text")

            session.execute(f"CREATE TABLE {cql_tbl} ({', '.join(cols_def)})")
            placeholders = ", ".join(["?"] * len(col_names))
            ins = session.prepare(f"INSERT INTO {cql_tbl} ({', '.join(col_names)}) VALUES ({placeholders})")
            batch = BatchStatement(consistency_level=ConsistencyLevel.ONE)
            for idx, (_, row) in enumerate(df.iterrows()):
                vals = [int(idx)]
                for c in df.columns:
                    v = row[c]
                    if pd.isna(v):
                        vals.append(None)
                    elif pd.api.types.is_integer_dtype(df[c]):
                        vals.append(int(v))
                    elif pd.api.types.is_float_dtype(df[c]):
                        vals.append(float(v))
                    else:
                        vals.append(str(v))
                batch.add(ins, vals)
                if (idx + 1) % 20 == 0:
                    session.execute(batch)
                    batch.clear()
            if len(batch) > 0:
                session.execute(batch)
            cnt = session.execute(f"SELECT count(*) FROM {cql_tbl}").one()[0]
            print(f"  Cassandra table {cql_tbl}: {cnt} rows")
        cluster.shutdown()
    except Exception as e:
        print(f"[WARN] Could not write ML tables to Cassandra: {e}")


def main():
    df = load_data()
    benchmarks = []

    r1 = run_regression(df, benchmarks)
    r2 = run_clustering(df, benchmarks)
    r3_res, r3_cm = run_classification(df, benchmarks)
    r4 = run_association_rules(df, benchmarks)
    r5 = run_time_series(df, benchmarks)
    r6 = run_pca(df, benchmarks)
    r7 = run_anomalies(df, benchmarks)
    r8 = run_neural_network(df, benchmarks)
    r9 = run_naive_bayes(df, benchmarks)
    r10 = run_knn(df, benchmarks)

    bench_df = pd.DataFrame(benchmarks)
    bench_df.to_csv(OUT_DIR / "00_models_benchmark.csv", index=False, encoding="utf-8-sig")

    write_ml_results_to_cassandra({
        "00_models_benchmark": bench_df,
        "01_regression_results": r1,
        "02_clustering_results": r2,
        "03_classification_results": r3_res,
        "03_confusion_matrix": r3_cm,
        "04_association_rules": r4,
        "05_timeseries_forecast": r5,
        "06_pca_results": r6,
        "07_anomalies_results": r7,
        "08_neural_network_results": r8,
        "09_naive_bayes_results": r9,
        "10_knn_comparison": r10,
    })

    print("\n=== ML BENCHMARK SUMMARY ===")
    print(bench_df[["Method_Group", "Model_Name", "Primary_Metric_Name", "Primary_Metric_Value", "Extra_Info"]].to_string(index=False))
    print(f"\nAll 12 CSV files exported to: {OUT_DIR}")


if __name__ == "__main__":
    main()
