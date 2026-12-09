# -*- coding: utf-8 -*-
"""
ЭТАП 1. Автоматический сбор данных за 2006–2026 гг.
Курсовой проект: «Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау»

Источники:
  1. World Bank REST API  IT.CEL.SETS.P2  -> data/raw/wb_mobile_subscriptions_per100.csv   (CSV, long)
  2. World Bank REST API  IT.NET.USER.ZS  -> data/raw/wb_internet_users_pct.xlsx           (XLSX, wide, как оригинальный WB-файл)
  3. World Bank REST API  NY.GDP.PCAP.CD + SP.POP.TOTL -> data/raw/wb_gdp_population.csv  (CSV, long/stacked)
     + доп. IT.NET.BBND.P2 (фиксированный ШПД), SP.URB.TOTL.IN.ZS (урбанизация)
  4. ITU / БНС АСПиР РК – реалистично синтезированные данные по трафику, покрытию 4G/5G,
     цене 1 ГБ, типам сетей и тарифам:
        data/raw/itu_mobile_traffic_synth.xlsx      (XLSX, 2 листа: 2006–2015 и 2016–2026 -> Append Queries)
        data/raw/itu_network_tariff_breakdown.json  (JSON, вложенные документы -> MongoDB / Power Query Web/JSON)
        data/raw/kz_regions_stat_gov_synth.xlsx/.pdf (регионы РК в формате БНС)

Если API недоступен (нет сети) — используется резервный путь: вручную скачанные .xls файлы World Bank
(data/raw/worldbank_manual_xls/ или корень проекта).
"""
import glob
import hashlib
import json
import time
import urllib.request
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
RAW = ROOT / "data" / "raw"
MANUAL = RAW / "worldbank_manual_xls"
RAW.mkdir(parents=True, exist_ok=True)

YEARS = list(range(2006, 2027))
WB_API = "https://api.worldbank.org/v2"
INDICATORS = {
    "IT.CEL.SETS.P2": "Mobile cellular subscriptions (per 100 people)",
    "IT.NET.USER.ZS": "Individuals using the Internet (% of population)",
    "NY.GDP.PCAP.CD": "GDP per capita (current US$)",
    "SP.POP.TOTL": "Population, total",
    "IT.NET.BBND.P2": "Fixed broadband subscriptions (per 100 people)",
    "SP.URB.TOTL.IN.ZS": "Urban population (% of total population)",
}
CIS = ["KAZ", "RUS", "UZB", "KGZ", "TJK", "TKM", "AZE", "ARM", "BLR", "MDA", "UKR", "GEO"]
LOG = {"started": datetime.now().isoformat(timespec="seconds"), "sources": []}


# ----------------------------------------------------------------------------------------
# World Bank API helpers
# ----------------------------------------------------------------------------------------
def http_json(url, retries=3, timeout=60):
    last = None
    for i in range(retries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "coursework-bigdata/1.0"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return json.loads(r.read().decode("utf-8"))
        except Exception as e:  # noqa
            last = e
            time.sleep(2 * (i + 1))
    raise last


def fetch_wb_indicator(code):
    """Скачивает индикатор по всем странам за 2006–2026 через REST API World Bank (JSON, пагинация)."""
    rows, page, pages = [], 1, 1
    while page <= pages:
        url = (f"{WB_API}/country/all/indicator/{code}?format=json&date=2006:2026"
               f"&per_page=20000&page={page}")
        js = http_json(url)
        meta, data = js[0], js[1] or []
        pages = int(meta.get("pages", 1))
        for d in data:
            rows.append({
                "Country_Code": d.get("countryiso3code") or d["country"]["id"],
                "Country_Name": d["country"]["value"],
                "Year": int(d["date"]),
                "Value": d["value"],
            })
        page += 1
    df = pd.DataFrame(rows)
    df = df[df["Country_Code"].astype(str).str.len() == 3]
    return df, f"{WB_API}/country/all/indicator/{code}?format=json&date=2006:2026"


def find_local_xls(code):
    pats = [str(MANUAL / f"API_{code}_*.xls*"), str(ROOT / f"API_{code}_*.xls*")]
    for p in pats:
        hits = glob.glob(p)
        if hits:
            return hits[0]
    return None


def read_local_xls(code):
    path = find_local_xls(code)
    if not path:
        return None, None
    wide = pd.read_excel(path, sheet_name="Data", skiprows=3)
    year_cols = [c for c in wide.columns if str(c).split(".")[0].isdigit()
                 and 2006 <= int(str(c).split(".")[0]) <= 2026]
    long = wide.melt(id_vars=["Country Name", "Country Code"], value_vars=year_cols,
                     var_name="Year", value_name="Value")
    long["Year"] = long["Year"].astype(str).str.split(".").str[0].astype(int)
    long = long.rename(columns={"Country Name": "Country_Name", "Country Code": "Country_Code"})
    return long[["Country_Code", "Country_Name", "Year", "Value"]], path


def get_indicator(code):
    try:
        df, url = fetch_wb_indicator(code)
        mode = "api"
        print(f"  [API]   {code}: {len(df)} rows")
    except Exception as e:
        print(f"  [WARN]  API unavailable for {code}: {e.__class__.__name__}; fallback to local xls")
        df, url = read_local_xls(code)
        mode = "local_xls"
        if df is None:
            raise RuntimeError(f"No API and no local file for {code}")
        print(f"  [LOCAL] {code}: {len(df)} rows from {Path(url).name}")
    LOG["sources"].append({"indicator": code, "name": INDICATORS[code], "mode": mode,
                           "source": str(url), "rows": int(len(df))})
    return df


def get_country_metadata():
    try:
        js = http_json(f"{WB_API}/country?format=json&per_page=400")
        rows = []
        for c in js[1]:
            rows.append({
                "Country_Code": c["id"], "ISO2": c["iso2Code"], "Country_Name": c["name"],
                "Region": c["region"]["value"].strip(), "Income_Group": c["incomeLevel"]["value"].strip(),
                "Capital_City": c["capitalCity"],
                "Longitude": float(c["longitude"]) if c["longitude"] else None,
                "Latitude": float(c["latitude"]) if c["latitude"] else None,
            })
        meta = pd.DataFrame(rows)
        mode = "api"
    except Exception as e:
        print(f"  [WARN]  country metadata API unavailable: {e.__class__.__name__}; using local xls")
        path = find_local_xls("IT.CEL.SETS.P2")
        m = pd.read_excel(path, sheet_name="Metadata - Countries")
        meta = m.rename(columns={"Country Code": "Country_Code", "TableName": "Country_Name",
                                 "IncomeGroup": "Income_Group"})[
            ["Country_Code", "Country_Name", "Region", "Income_Group"]]
        meta["Region"] = meta["Region"].fillna("Aggregates")
        meta["Income_Group"] = meta["Income_Group"].fillna("Aggregates")
        mode = "local_xls"
    LOG["sources"].append({"indicator": "country_metadata", "mode": mode, "rows": int(len(meta))})
    return meta


# ----------------------------------------------------------------------------------------
# Helpers for the synthetic ITU block
# ----------------------------------------------------------------------------------------
def fill_series(s, lo=None, hi=None, log=False):
    """Интерполяция пропусков + экстраполяция трендом последних лет (только для генерации Источника 4)."""
    s = s.reindex(YEARS).astype(float)
    if s.notna().sum() == 0:
        return s
    x = np.log(s) if log else s.copy()
    x = x.interpolate(limit_area="inside")
    known = x.dropna()
    # forward
    if known.index.max() < YEARS[-1]:
        tail = known.iloc[-4:]
        slope = np.polyfit(tail.index, tail.values, 1)[0] if len(tail) >= 2 else 0
        for y in range(known.index.max() + 1, YEARS[-1] + 1):
            x[y] = x[y - 1] + slope * 0.8
    # backward
    if known.index.min() > YEARS[0]:
        head = known.iloc[:4]
        slope = np.polyfit(head.index, head.values, 1)[0] if len(head) >= 2 else 0
        for y in range(known.index.min() - 1, YEARS[0] - 1, -1):
            x[y] = x[y + 1] - slope
    out = np.exp(x) if log else x
    if lo is not None or hi is not None:
        out = out.clip(lower=lo, upper=hi)
    return out


def crng(code, salt=""):
    h = int(hashlib.md5((code + salt).encode()).hexdigest()[:8], 16)
    return np.random.default_rng(h)


# Глобальная траектория среднего месячного трафика на 1 мобильного интернет-пользователя (ГБ/мес.)
# откалибрована по Ericsson Mobility Report / ITU Facts & Figures (порядок величин).
G_ANCHORS = {2006: 0.006, 2008: 0.025, 2010: 0.09, 2012: 0.32, 2014: 0.95, 2016: 2.3,
             2018: 4.8, 2020: 8.6, 2022: 13.0, 2024: 18.5, 2026: 25.0}
G = pd.Series(G_ANCHORS).reindex(range(2006, 2027))
G = np.exp(np.log(G).interpolate())

LAUNCH = {  # (3G, 4G, 5G) для ключевых стран — по открытым данным операторов
    "KAZ": (2010, 2013, 2024), "USA": (2003, 2010, 2019), "KOR": (2003, 2011, 2019),
    "CHN": (2009, 2014, 2019), "RUS": (2007, 2012, None), "IND": (2010, 2016, 2022),
    "JPN": (2002, 2010, 2020), "DEU": (2004, 2010, 2019), "GBR": (2003, 2012, 2019),
    "UZB": (2008, 2014, 2023), "KGZ": (2008, 2013, None), "TUR": (2009, 2016, 2025),
    "FIN": (2004, 2010, 2019), "ARE": (2006, 2011, 2019), "SAU": (2006, 2011, 2019),
}
BASE = {"High income": (2004, 2011, 2019, 97, 85), "Upper middle income": (2008, 2014, 2022, 92, 45),
        "Lower middle income": (2010, 2016, 2024, 80, 18), "Low income": (2012, 2019, None, 55, 0)}


def coverage(year, launch, cmax, tau):
    if launch is None or year < launch:
        return 0.0
    return float(cmax * (1 - np.exp(-(year - launch + 1) / tau)))


def build_synthetic(meta, panel):
    """Источник 4: ITU-подобные данные о трафике, покрытии, ценах, сетях и тарифах."""
    recs, docs = [], []
    countries = meta[meta["Region"] != "Aggregates"]
    for _, m in countries.iterrows():
        code = m["Country_Code"]
        sub = panel[panel["Country_Code"] == code].set_index("Year")
        if sub.empty or sub["NY.GDP.PCAP.CD"].notna().sum() < 8 or sub["SP.POP.TOTL"].notna().sum() < 8:
            continue
        gdp = fill_series(sub["NY.GDP.PCAP.CD"], lo=150, log=True)
        pop = fill_series(sub["SP.POP.TOTL"], lo=1e4, log=True)
        net = fill_series(sub["IT.NET.USER.ZS"], lo=0.1, hi=99.8) if sub["IT.NET.USER.ZS"].notna().sum() >= 5 \
            else pd.Series(np.clip(5 + 4 * (np.array(YEARS) - 2006) * (np.log10(gdp.values) - 2), 1, 99), index=YEARS)
        urb = fill_series(sub["SP.URB.TOTL.IN.ZS"], lo=5, hi=100) if sub["SP.URB.TOTL.IN.ZS"].notna().sum() >= 5 \
            else pd.Series(55.0, index=YEARS)
        inc = m["Income_Group"] if m["Income_Group"] in BASE else "Lower middle income"
        r = crng(code)
        b3, b4, b5, c4max, c5max = BASE[inc]
        if code in LAUNCH:
            l3, l4, l5 = LAUNCH[code]
        else:
            l3 = b3 + int(r.integers(-1, 3))
            l4 = b4 + int(r.integers(-1, 3))
            l5 = None if b5 is None else b5 + int(r.integers(0, 4))
            if l5 is not None and l5 > 2026:
                l5 = None
            if inc == "Low income" and r.random() < 0.15:
                l5 = 2025
        c3max = min(99, c4max + 3)
        c4max = float(np.clip(c4max + r.normal(0, 4), 25, 99.5))
        c5max = float(np.clip(c5max + r.normal(0, 10), 5, 98)) if l5 else 0.0
        re_traffic = 0.0 if code == "KAZ" else r.normal(0, 0.22)
        re_cost = 0.0 if code == "KAZ" else r.normal(0, 0.25)
        tau4 = r.uniform(2.2, 3.8)
        anomaly_years = set(r.choice(YEARS[3:], size=1, replace=False)) if r.random() < 0.25 else set()
        if code == "KAZ":  # ряд Казахстана — опорный для Time Series, без искусственных выбросов
            anomaly_years = set()

        for y in YEARS:
            c3 = coverage(y, l3, c3max, 2.5)
            c4 = coverage(y, l4, c4max, tau4)
            c5 = coverage(y, l5, c5max, 2.0)
            g = gdp[y]
            smart = float(np.clip(98 / (1 + np.exp(-(y - (2014.5 - 2.2 * np.log10(g / 4000))) / 2.3)), 1, 96))
            mob_share = 0.25 + 0.70 / (1 + np.exp(-(y - 2013) / 2.5))
            users = pop[y] * net[y] / 100 * mob_share
            tech = (0.25 + 0.25 * c3 / 100 + 0.50 * c4 / 100) * (1 + 0.45 * c5 / 100)
            covid = 1.18 if y == 2020 else (1.07 if y == 2021 else 1.0)
            noise = np.exp(r.normal(0, 0.06))
            avg_gb = G[y] * (g / 11000) ** 0.25 * np.exp(re_traffic) * tech * covid * noise
            if y in anomaly_years:  # редкие аномальные выбросы отчётности (для Anomaly Detection)
                avg_gb *= r.uniform(1.9, 3.0)
            traffic_pb = users * avg_gb * 12 / 1e6
            cost = max(0.05, 30 * np.exp(-0.215 * (y - 2006)) * (g / 10000) ** 0.35
                       * np.exp(re_cost) * np.exp(r.normal(0, 0.08)))
            speed = (0.4 + 3 * c3 / 100 + 28 * c4 / 100 + 160 * c5 / 100) * (g / 11000) ** 0.15 * np.exp(r.normal(0, 0.1))
            dom = "5G" if c5 > 50 else ("4G" if c4 > 40 else ("3G" if c3 > 30 else "2G"))
            if cost > 8:
                tariff = "Prepaid|Pay-As-You-Go"
            elif avg_gb < 2:
                tariff = "Prepaid|Bundle_Small"
            elif avg_gb < 15:
                tariff = ("Postpaid" if g > 20000 else "Prepaid") + "|Bundle_Large"
            else:
                tariff = ("Postpaid" if g > 20000 else "Prepaid") + "|Unlimited"
            recs.append({
                "Country_Code": code, "Year": y,
                "Mobile_Internet_Users_Mln": round(users / 1e6, 4),
                "Mobile_Data_Traffic_PB": round(traffic_pb, 4),
                "Avg_Traffic_Per_User_GB": round(avg_gb, 4),
                "4G_5G_Coverage_Pct": round(max(c4, c5), 2),
                "3G_Coverage_Pct": round(c3, 2), "4G_Coverage_Pct": round(c4, 2), "5G_Coverage_Pct": round(c5, 2),
                "Smartphone_Penetration_Pct": round(smart, 2),
                "Cost_Per_1GB_USD": round(cost, 3),
                "Avg_Download_Speed_Mbps": round(speed, 2),
                "Dominant_Network": dom, "Tariff_Plan": tariff,
                "Launch_4G_Year": l4, "Launch_5G_Year": l5 if l5 else None,
                "Source_Note": "Synthesized; calibrated on ITU Facts&Figures / Ericsson MR / BNS RK",
            })
            # --- JSON-документ (полуструктурированный): разбивка по типам сетей и тарифам
            w = {"2G": max(0.01, 1 - c3 / 100) * 0.08, "3G": c3 / 100 * 1.0, "4G": c4 / 100 * 6.0, "5G": c5 / 100 * 16.0}
            sw = sum(w.values())
            tariffs = []
            t_mix = {"Pay-As-You-Go": max(0.02, min(0.9, cost / 20)),
                     "Bundle_Small": max(0.05, 1 / (1 + avg_gb)),
                     "Bundle_Large": min(0.6, avg_gb / 20 + 0.05),
                     "Unlimited": max(0.0, min(0.5, (avg_gb - 8) / 40))}
            st = sum(t_mix.values())
            for tname, tv in t_mix.items():
                vol = {"Pay-As-You-Go": 0.5, "Bundle_Small": 2, "Bundle_Large": 15, "Unlimited": 60}[tname]
                tariffs.append({"tariff": tname, "subscriber_share_pct": round(100 * tv / st, 2),
                                "monthly_price_usd": round(max(1.0, min(cost * vol, cost * 30) * 0.6 + 1.5), 2),
                                "included_gb": vol if tname != "Unlimited" else None})
            docs.append({
                "country_code": code, "year": y,
                "network_breakdown": [
                    {"network_type": k, "traffic_share_pct": round(100 * v / sw, 2),
                     "traffic_pb": round(traffic_pb * v / sw, 4),
                     "coverage_pct": round({"2G": 99.0, "3G": c3, "4G": c4, "5G": c5}[k], 2)}
                    for k, v in w.items()],
                "tariffs": tariffs,
            })
    return pd.DataFrame(recs), docs


KZ_REGIONS = [  # (регион, доля населения, индекс цифровизации)
    ("г. Астана", 0.068, 1.45), ("г. Алматы", 0.106, 1.50), ("г. Шымкент", 0.060, 1.10),
    ("Абайская", 0.031, 0.85), ("Акмолинская", 0.038, 0.90), ("Актюбинская", 0.046, 1.00),
    ("Алматинская", 0.074, 0.88), ("Атырауская", 0.035, 1.15), ("Западно-Казахстанская", 0.035, 0.95),
    ("Жамбылская", 0.059, 0.82), ("Жетысуская", 0.035, 0.80), ("Карагандинская", 0.057, 1.05),
    ("Костанайская", 0.042, 0.92), ("Кызылординская", 0.041, 0.84), ("Мангистауская", 0.040, 1.12),
    ("Павлодарская", 0.039, 1.02), ("Северо-Казахстанская", 0.026, 0.86), ("Туркестанская", 0.104, 0.75),
    ("Улытауская", 0.011, 0.90), ("Восточно-Казахстанская", 0.037, 0.97),
]


def build_kz_regions(traffic, panel):
    kz = traffic[traffic["Country_Code"] == "KAZ"].set_index("Year")
    rows = []
    r = np.random.default_rng(2024)
    for reg, share, idx in KZ_REGIONS:
        for y in YEARS:
            users = kz.loc[y, "Mobile_Internet_Users_Mln"] * 1000 * share * (0.85 + 0.15 * idx)
            avg = kz.loc[y, "Avg_Traffic_Per_User_GB"] * idx ** 0.8 * np.exp(r.normal(0, 0.05))
            rows.append({"Регион": reg, "Год": y,
                         "Абоненты_с_доступом_в_интернет_тыс": round(users, 1),
                         "Объем_мобильного_трафика_ТБ": round(users * 1000 * avg * 12 / 1000, 1),
                         "Средний_трафик_на_абонента_ГБ_мес": round(avg, 3),
                         "Источник": "БНС АСПиР РК (stat.gov.kz) — реконструкция/синтез"})
    return pd.DataFrame(rows)


def save_kz_pdf(df, path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_pdf import PdfPages
    piv = df.pivot_table(index="Регион", columns="Год", values="Объем_мобильного_трафика_ТБ").round(0)
    with PdfPages(path) as pdf:
        for chunk in [list(range(2006, 2017)), list(range(2016, 2027))]:
            fig, ax = plt.subplots(figsize=(16, 8))
            ax.axis("off")
            ax.set_title("Объем мобильного интернет-трафика по регионам РК, ТБ (БНС АСПиР РК, реконструкция)", fontsize=12)
            t = ax.table(cellText=piv[chunk].astype(int).values, rowLabels=piv.index,
                         colLabels=[str(c) for c in chunk], loc="center", cellLoc="right")
            t.auto_set_font_size(False)
            t.set_fontsize(7)
            t.scale(1, 1.25)
            pdf.savefig(fig, bbox_inches="tight")
            plt.close(fig)


# ----------------------------------------------------------------------------------------
def main():
    print("== ЭТАП 1: сбор данных World Bank / ITU / БНС РК, 2006–2026 ==")
    meta = get_country_metadata()
    data = {code: get_indicator(code) for code in INDICATORS}

    # --- Источник 1: CSV (long)
    d = data["IT.CEL.SETS.P2"].rename(columns={"Value": "Mobile_Subs_per100"})
    d.to_csv(RAW / "wb_mobile_subscriptions_per100.csv", index=False, encoding="utf-8")

    # --- Источник 2: XLSX (wide — годы в столбцах, как в оригинальном файле WB; в Power Query -> Unpivot)
    d = data["IT.NET.USER.ZS"]
    d = d.drop_duplicates(["Country_Code", "Year"])
    names = d.drop_duplicates("Country_Code").set_index("Country_Code")["Country_Name"]
    wide = d.pivot(index="Country_Code", columns="Year", values="Value").reindex(columns=YEARS)
    wide.insert(0, "Country_Name", names.reindex(wide.index))
    wide = wide.reset_index()
    wide.columns = [str(c) for c in wide.columns]
    with pd.ExcelWriter(RAW / "wb_internet_users_pct.xlsx", engine="openpyxl") as xw:
        wide.to_excel(xw, sheet_name="Data", index=False)
        pd.DataFrame({"Indicator_Code": ["IT.NET.USER.ZS"], "Indicator_Name": [INDICATORS["IT.NET.USER.ZS"]],
                      "Source": ["World Bank WDI / ITU"]}).to_excel(xw, sheet_name="Metadata", index=False)

    # --- Источник 3: CSV (stacked: GDP + Population -> в Power Query Pivot)
    parts = []
    for code in ["NY.GDP.PCAP.CD", "SP.POP.TOTL"]:
        x = data[code].copy()
        x.insert(2, "Indicator_Code", code)
        x.insert(3, "Indicator_Name", INDICATORS[code])
        parts.append(x)
    pd.concat(parts).to_csv(RAW / "wb_gdp_population.csv", index=False, encoding="utf-8")

    # --- доп. индикаторы
    data["IT.NET.BBND.P2"].rename(columns={"Value": "Fixed_Broadband_per100"}).to_csv(
        RAW / "wb_fixed_broadband_per100.csv", index=False)
    data["SP.URB.TOTL.IN.ZS"].rename(columns={"Value": "Urban_Pop_Pct"}).to_csv(
        RAW / "wb_urban_population_pct.csv", index=False)
    meta.to_json(RAW / "wb_countries_metadata.json", orient="records", force_ascii=False, indent=1)

    # --- Источник 4: синтез ITU / БНС
    panel = None
    for code, x in data.items():
        x = x[["Country_Code", "Year", "Value"]].rename(columns={"Value": code}).drop_duplicates(["Country_Code", "Year"])
        panel = x if panel is None else panel.merge(x, on=["Country_Code", "Year"], how="outer")
    traffic, docs = build_synthetic(meta, panel)
    with pd.ExcelWriter(RAW / "itu_mobile_traffic_synth.xlsx", engine="openpyxl") as xw:
        traffic[traffic.Year <= 2015].to_excel(xw, sheet_name="Traffic_2006_2015", index=False)
        traffic[traffic.Year >= 2016].to_excel(xw, sheet_name="Traffic_2016_2026", index=False)
        pd.DataFrame({
            "Field": list(traffic.columns),
            "Description": ["ISO3", "Год", "Пользователи мобильного интернета, млн", "Годовой мобильный трафик, ПБ",
                            "Средний трафик на пользователя, ГБ/мес", "Покрытие населения 4G или 5G, %",
                            "Покрытие 3G, %", "Покрытие 4G, %", "Покрытие 5G, %", "Проникновение смартфонов, %",
                            "Стоимость 1 ГБ, USD", "Средняя скорость загрузки, Мбит/с", "Доминирующая сеть",
                            "Тариф (Тип|Пакет)", "Год запуска 4G", "Год запуска 5G", "Примечание"]
        }).to_excel(xw, sheet_name="README", index=False)
    with open(RAW / "itu_network_tariff_breakdown.json", "w", encoding="utf-8") as f:
        json.dump({"source": "ITU DataHub (structure) — synthesized breakdown", "generated": LOG["started"],
                   "records": docs}, f, ensure_ascii=False)
    kz = build_kz_regions(traffic, panel)
    kz.to_excel(RAW / "kz_regions_stat_gov_synth.xlsx", index=False, sheet_name="Регионы_РК")
    save_kz_pdf(kz, RAW / "kz_regions_stat_gov_synth.pdf")
    LOG["sources"] += [
        {"indicator": "ITU traffic (synth)", "file": "itu_mobile_traffic_synth.xlsx", "rows": int(len(traffic)),
         "countries": int(traffic.Country_Code.nunique())},
        {"indicator": "ITU network/tariff (synth)", "file": "itu_network_tariff_breakdown.json", "docs": len(docs)},
        {"indicator": "BNS RK regions (synth)", "file": "kz_regions_stat_gov_synth.xlsx/.pdf", "rows": int(len(kz))},
    ]
    LOG["finished"] = datetime.now().isoformat(timespec="seconds")
    with open(RAW / "download_log.json", "w", encoding="utf-8") as f:
        json.dump(LOG, f, ensure_ascii=False, indent=2)
    print(f"Countries in synthetic panel: {traffic.Country_Code.nunique()}, rows: {len(traffic)}")
    print(traffic[traffic.Country_Code == "KAZ"][["Year", "Avg_Traffic_Per_User_GB", "Mobile_Data_Traffic_PB",
                                                   "4G_5G_Coverage_Pct", "Cost_Per_1GB_USD"]].to_string(index=False))
    print("Done ->", RAW)


if __name__ == "__main__":
    main()
