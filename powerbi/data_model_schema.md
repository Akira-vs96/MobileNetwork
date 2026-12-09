# Модель данных Power BI (Star Schema)

Проект: **«Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау» (2006–2026 + прогноз 2027–2034)**

---

## 1. Архитектура «Звезда» (Star Schema)

```
                    +--------------------+
                    |    Dim_Region      |
                    |  Region (PK)       |
                    +---------+----------+
                              | 1
                              | *
+-------------------+   1   +-v------------------+   *   +--------------------+
|   Dim_Calendar    +------>| Fact_Mobile_Usage  |<------+    Dim_Country     |
| Year (PK,2006-34) |   *   | Key (PK)           |   1   | Country_Code (PK)  |
| Period, IsForecast|       | Country_Code (FK)  |       | Country_Name       |
+---------+---------+       | Year (FK)          |       | Region, IncomeGroup|
          | 1               | Traffic_PB, GB/mo  |       | Is_CIS, Lat, Lon   |
          |                 | Cost_1GB, 4G/5G %  |       +---------+----------+
          |                 +--------------------+                 | 1
          |                                                        |
          |   *    +---------------------------------------+   *   |
          +------->| ML-таблицы (/output/ml_results/*.csv) |<------+
                   | 01_regression_results                 |
                   | 02_clustering_results (Country_Code)  |
                   | 06_pca_results (Country_Code, Year)   |
                   | 07_anomalies_results (Country_Code,Y) |
                   | 05_timeseries_forecast (Year)         |
                   +---------------------------------------+
```

---

## 2. Таблицы измерений (Dimensions)

### 2.1. `Dim_Country` (формируется в Power Query ссылкой на `Clean_Master_Data` → Remove Duplicates по `Country_Code`)
- **Первичный ключ:** `Country_Code` (Text, ISO-3)
- **Столбцы:** `Country_Code`, `Country_Name`, `Country_Label`, `Region`, `Income_Group`, `Is_CIS`, `Capital_City`, `Latitude`, `Longitude`, `Launch_4G_Year`, `Launch_5G_Year`.
- **Категория данных (Data Category):** `Country_Name` → `Country/Region`, `Latitude` → `Latitude`, `Longitude` → `Longitude`.

### 2.2. `Dim_Calendar` (создается в DAX / Power Query на диапазон **2006–2034**)
```dax
Dim_Calendar = 
VAR YearsTable = GENERATESERIES(2006, 2034, 1)
RETURN
SELECTCOLUMNS(
    YearsTable,
    "Year", [Value],
    "Date", DATE([Value], 1, 1),
    "Period",
        SWITCH(TRUE(),
            [Value] <= 2010, "2006-2010 (3G Era)",
            [Value] <= 2015, "2011-2015 (4G Launch)",
            [Value] <= 2020, "2016-2020 (4G Mass & COVID)",
            [Value] <= 2026, "2021-2026 (5G & AI Era)",
            "2027-2034 (ML Forecast)"
        ),
    "Is_Forecast_Year", IF([Value] > 2026, "Forecast", "Historical/Nowcast")
)
```
- **Первичный ключ:** `Year` (Whole Number). Пометьте `Dim_Calendar` как таблицу дат по столбцу `Date`.

### 2.3. `Dim_Region`
- **Первичный ключ:** `Region` (Text, 7 макрорегионов World Bank).

---

## 3. Таблицы фактов и результатов ML

| Таблица в Power BI | Источник файла | Ключ связи |
|---|---|---|
| `Fact_Mobile_Usage` | `data/processed/clean_master_data.csv` (или лист `Clean_Master_Data`) | `Country_Code`, `Year`, `Region` |
| `Fact_Group_By` | `data/processed/group_by_region_year.csv` | `Region`, `Year` |
| `Strat_Action_Plan` | `data/processed/strategic_plan_kz.csv` | Справочная (стратегический план РК) |
| `ML_00_Benchmark` | `output/ml_results/00_models_benchmark.csv` | Справочная (без связи) |
| `ML_01_Regression` | `output/ml_results/01_regression_results.csv` | `Country_Code`, `Year` |
| `ML_02_Clustering` | `output/ml_results/02_clustering_results.csv` | `Country_Code` |
| `ML_03_Classification` | `output/ml_results/03_classification_results.csv` | Справочная (сравнение моделей) |
| `ML_03_ConfusionMatrix` | `output/ml_results/03_confusion_matrix.csv` | Справочная |
| `ML_04_AssociationRules` | `output/ml_results/04_association_rules.csv` | Справочная |
| `ML_05_TimeSeries` | `output/ml_results/05_timeseries_forecast.csv` | `Year` |
| `ML_06_PCA` | `output/ml_results/06_pca_results.csv` | `Country_Code`, `Year` |
| `ML_07_Anomalies` | `output/ml_results/07_anomalies_results.csv` | `Country_Code`, `Year` |
| `ML_08_NeuralNet` | `output/ml_results/08_neural_network_results.csv` | Справочная (эпохи 1..50) |
| `ML_09_NaiveBayes` | `output/ml_results/09_naive_bayes_results.csv` | Справочная |
| `ML_10_kNN` | `output/ml_results/10_knn_comparison.csv` | Справочная |

---

## 4. Спецификация всех связей (Relationships)

| От (Many `*`) | К (One `1`) | Кардинальность | Направление фильтрации | Активна |
|---|---|---|---|---|
| `Fact_Mobile_Usage[Country_Code]` | `Dim_Country[Country_Code]` | `*:1` | Single (`Dim_Country` → `Fact`) | Да |
| `Fact_Mobile_Usage[Year]` | `Dim_Calendar[Year]` | `*:1` | Single (`Dim_Calendar` → `Fact`) | Да |
| `Fact_Mobile_Usage[Region]` | `Dim_Region[Region]` | `*:1` | Single (`Dim_Region` → `Fact`) | Да |
| `Fact_Group_By[Region]` | `Dim_Region[Region]` | `*:1` | Single | Да |
| `Fact_Group_By[Year]` | `Dim_Calendar[Year]` | `*:1` | Single | Да |
| `ML_01_Regression[Country_Code]` | `Dim_Country[Country_Code]` | `*:1` | Single | Да |
| `ML_01_Regression[Year]` | `Dim_Calendar[Year]` | `*:1` | Single | Да |
| `ML_02_Clustering[Country_Code]` | `Dim_Country[Country_Code]` | `*:1` (1:1 по 2024) | Single | Да |
| `ML_05_TimeSeries[Year]` | `Dim_Calendar[Year]` | `*:1` | Single | Да |
| `ML_06_PCA[Country_Code]` | `Dim_Country[Country_Code]` | `*:1` | Single | Да |
| `ML_06_PCA[Year]` | `Dim_Calendar[Year]` | `*:1` | Single | Да |
| `ML_07_Anomalies[Country_Code]` | `Dim_Country[Country_Code]` | `*:1` | Single | Да |
| `ML_07_Anomalies[Year]` | `Dim_Calendar[Year]` | `*:1` | Single | Да |
