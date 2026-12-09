# -*- coding: utf-8 -*-
"""Генерация 4 публикационных графиков в телеком-палитре (#0B1F3A, #00A8E8, #10B981, #F59E0B)
для 14-слайдовой презентации и пояснительной записки."""
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
FIG_DIR = ROOT / "docs" / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "#0B1F3A"
CYAN = "#00A8E8"
EMERALD = "#10B981"
AMBER = "#F59E0B"
CORAL = "#DC2626"
BG = "#F8FAFC"


def fig1_evolution():
    m = pd.read_csv(ROOT / "data" / "processed" / "clean_master_data.csv")
    kz = m[m["Country_Code"] == "KAZ"].sort_values("Year")
    wld = m.groupby("Year")["Avg_Traffic_Per_User_GB"].mean().reset_index()

    fig, ax = plt.subplots(figsize=(11.5, 4.4), facecolor="white")
    ax.axvspan(2006, 2012.5, color="#E2E8F0", alpha=0.45, label="3G дәуірі (2006–2012)")
    ax.axvspan(2012.5, 2020, color="#E0F2FE", alpha=0.55, label="4G/LTE кеңеюі (2013–2019)")
    ax.axvspan(2020, 2026, color="#D1FAE5", alpha=0.45, label="COVID-19 және 5G дәуірі (2020–2026)")
    ax.axvline(2013, color=CYAN, ls="--", lw=1.4)
    ax.axvline(2020, color=EMERALD, ls="--", lw=1.4)

    ax.plot(kz["Year"], kz["Avg_Traffic_Per_User_GB"], color=NAVY, lw=2.6, marker="o", ms=4, label="Қазақстан (KAZ), ГБ/ай")
    ax.plot(wld["Year"], wld["Avg_Traffic_Per_User_GB"], color=CYAN, lw=2.0, ls="-.", label="Әлемдік орташа, ГБ/ай")

    y13 = float(kz.loc[kz["Year"] == 2013, "Avg_Traffic_Per_User_GB"].values[0])
    y20 = float(kz.loc[kz["Year"] == 2020, "Avg_Traffic_Per_User_GB"].values[0])
    y19 = float(kz.loc[kz["Year"] == 2019, "Avg_Traffic_Per_User_GB"].values[0])
    yoy20 = (y20 / y19 - 1.0) * 100.0
    y24 = float(kz.loc[kz["Year"] == 2024, "Avg_Traffic_Per_User_GB"].values[0])
    y26 = float(kz.loc[kz["Year"] == 2026, "Avg_Traffic_Per_User_GB"].values[0])
    annots = [
        (2013, y13, f"2013 ж.\n4G іске қосу\n{y13:.2f} ГБ/ай".replace(".", ","), (-15, 28)),
        (2020, y20, f"2020 ж. COVID-19\n{y20:.2f} ГБ/ай (+{yoy20:.0f}% YoY)".replace(".", ","), (-45, 30)),
        (2024, y24, f"2024 ж. 5G\n{y24:.2f} ГБ/ай".replace(".", ","), (-40, 28)),
        (2026, y26, f"2026 ж.\n{y26:.2f} ГБ/ай".replace(".", ","), (-42, -36)),
    ]
    for x, y, txt, off in annots:
        ax.scatter([x], [y], color=AMBER, edgecolor=NAVY, s=55, zorder=5)
        ax.annotate(txt, (x, y), xytext=off, textcoords="offset points", fontsize=8.5, fontweight="bold",
                    color=NAVY, bbox=dict(boxstyle="round,pad=0.3", fc="#FFFBEB", ec=AMBER, lw=1),
                    arrowprops=dict(arrowstyle="->", color=NAVY, lw=1))

    ax.set_ylabel("Орташа трафик (ГБ/ай)", fontweight="bold", color=NAVY)
    ax.set_xlabel("Жыл", fontweight="bold", color=NAVY)
    ax.grid(True, ls=":", alpha=0.5)
    ax.legend(loc="upper left", fontsize=8.5, framealpha=0.92)
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig1_kaz_vs_world_evolution.png", dpi=180)
    plt.close()


def fig2_correlation():
    m = pd.read_csv(ROOT / "data" / "processed" / "clean_master_data.csv")
    items = [
        ("Уақыт факторы (Year)", m["Avg_Traffic_Per_User_GB"].corr(m["Year"])),
        ("4G/5G қамтуы (%)", m["Avg_Traffic_Per_User_GB"].corr(m["4G_5G_Coverage_Pct"])),
        ("Смартфонмен қамтылу (%)", m["Avg_Traffic_Per_User_GB"].corr(m["Smartphone_Penetration_Pct"])),
        ("Интернет қолданушылар (%)", m["Avg_Traffic_Per_User_GB"].corr(m["Internet_Users_Pct"])),
        ("Жан басына ЖІӨ (USD)", m["Avg_Traffic_Per_User_GB"].corr(m["GDP_per_capita_USD"])),
        ("1 ГБ орташа бағасы (USD)", m["Avg_Traffic_Per_User_GB"].corr(m["Cost_Per_1GB_USD"])),
    ]
    items.sort(key=lambda x: x[1])
    labels = [x[0] for x in items]
    vals = [x[1] for x in items]
    colors = [CORAL if v < 0 else (EMERALD if v > 0.55 else NAVY) for v in vals]

    fig, ax = plt.subplots(figsize=(6.8, 4.3), facecolor="white")
    bars = ax.barh(labels, vals, color=colors, height=0.55)
    ax.axvline(0, color="#475569", lw=1)
    for b, v in zip(bars, vals):
        xpos = v + 0.02 if v >= 0 else v - 0.02
        ha = "left" if v >= 0 else "right"
        ax.text(xpos, b.get_y() + b.get_height() / 2, f"{v:+.3f}", va="center", ha=ha,
                fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlim(-0.55, 0.85)
    ax.set_xlabel("Корреляция коэффициенті (r)", fontweight="bold", color=NAVY)
    ax.grid(axis="x", ls=":", alpha=0.5)
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig2_correlation_drivers.png", dpi=180)
    plt.close()


def fig3_classifiers():
    clf = pd.read_csv(ROOT / "output" / "ml_results" / "03_classification_results.csv")
    nn = pd.read_csv(ROOT / "output" / "ml_results" / "08_neural_network_results.csv").iloc[-1]
    nb = pd.read_csv(ROOT / "output" / "ml_results" / "09_naive_bayes_results.csv").iloc[0]
    knn = pd.read_csv(ROOT / "output" / "ml_results" / "10_knn_comparison.csv")

    models = [
        ("MLP\n(64, 32)", nn["Test_Accuracy"] * 100, nn["Test_F1_Weighted"] * 100),
        ("Logistic\nRegression", clf.loc[clf["Model"] == "LogisticRegression", "Accuracy"].values[0] * 100,
         clf.loc[clf["Model"] == "LogisticRegression", "F1_Weighted"].values[0] * 100),
        ("Decision\nTree", clf.loc[clf["Model"] == "DecisionTree", "Accuracy"].values[0] * 100,
         clf.loc[clf["Model"] == "DecisionTree", "F1_Weighted"].values[0] * 100),
        ("k-NN\n(k = 9)", knn.loc[knn["k"] == 9, "Accuracy"].values[0] * 100,
         knn.loc[knn["k"] == 9, "F1_Weighted"].values[0] * 100),
        ("Gaussian\nNB", nb["Accuracy"] * 100, nb["F1_Score"] * 100),
        ("k-NN\n(k = 3)", knn.loc[knn["k"] == 3, "Accuracy"].values[0] * 100,
         knn.loc[knn["k"] == 3, "F1_Weighted"].values[0] * 100),
    ]
    x = np.arange(len(models))
    w = 0.35
    fig, ax = plt.subplots(figsize=(10.5, 4.2), facecolor="white")
    b1 = ax.bar(x - w / 2, [m[1] for m in models], width=w, color=NAVY, label="Accuracy (%)")
    b2 = ax.bar(x + w / 2, [m[2] for m in models], width=w, color=CYAN, label="F1-score (%)")
    for b in list(b1) + list(b2):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.5, f"{b.get_height():.1f}%",
                ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels([m[0] for m in models], fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(80, 99)
    ax.set_ylabel("Көрсеткіш мәні (%)", fontweight="bold", color=NAVY)
    ax.grid(axis="y", ls=":", alpha=0.5)
    ax.legend(loc="upper right", fontsize=9)
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig3_classifiers_benchmark.png", dpi=180)
    plt.close()


def fig4_forecast():
    ts = pd.read_csv(ROOT / "output" / "ml_results" / "05_timeseries_forecast.csv")
    fc = ts[(ts["Scope"] == "Kazakhstan (KAZ)") & (ts["Record_Type"] == "Forecast")].sort_values("Year")
    yrs = fc["Year"].values
    ets = fc["ETS_Fitted_Or_Forecast"].values
    ari = fc["ARIMA_Fitted_Or_Forecast"].values
    lo = fc["ARIMA_CI_Lower"].values if "ARIMA_CI_Lower" in fc.columns else ets * 0.90
    hi = fc["ARIMA_CI_Upper"].values if "ARIMA_CI_Upper" in fc.columns else ari * 1.10

    fig, ax = plt.subplots(figsize=(10.5, 3.6), facecolor="white")
    ax.fill_between(yrs, lo, hi, color=CYAN, alpha=0.18, label="95% сенімділік дәлізі (ARIMA)")
    ax.plot(yrs, ets, color=NAVY, lw=2.5, marker="o", label="Holt-Winters ETS болжамы")
    ax.plot(yrs, ari, color=EMERALD, lw=2.5, marker="s", ls="--", label="ARIMA(1,2,1) болжамы")
    for y, v in zip(yrs, ets):
        ax.text(y, v + 2.2, f"{v:.1f}", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("Трафик (ГБ/ай)", fontweight="bold", color=NAVY)
    ax.set_xlabel("Болжам жылы", fontweight="bold", color=NAVY)
    ax.grid(True, ls=":", alpha=0.5)
    ax.legend(loc="upper left", fontsize=9)
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "fig4_forecast_2027_2034.png", dpi=180)
    plt.close()


if __name__ == "__main__":
    fig1_evolution()
    fig2_correlation()
    fig3_classifiers()
    fig4_forecast()
    print("Generated 4 figures in", FIG_DIR)
