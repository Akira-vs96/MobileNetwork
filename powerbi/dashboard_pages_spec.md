# Спецификация дашборда Power BI (11 страниц, графики и фильтры)

Проект: **«Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау» (2006–2026 + прогноз 2027–2034)**

---

## Общие настройки дизайна и фильтров
- **Цветовая палитра (Corporate Telecom):** Основной `#1F4E78` (темно-синий), акцент `#00B0F0` (циан 5G), предупреждение/аномалия `#D9534F` (красный), успех `#2E7D32` (зеленый), фон `#F5F7FA`.
- **Сквозные срезы (Sync Slicers на страницах 1–4):**
  - `Dim_Calendar[Year]` (Between / Range 2006–2026)
  - `Dim_Region[Region]` (Dropdown)
  - `Dim_Country[Income_Group]` (Dropdown)
  - `Dim_Country[Is_CIS]` (Tile: CIS / Non-CIS)

---

## Страница 1. Executive Overview (Глобальный обзор 2006–2026)
- **KPI-карточки (4 шт.):**
  1. `Total Traffic (EB)` (в эксабайтах)
  2. `Avg Traffic Per User (GB/mo)`
  3. `Total Mobile Internet Users (Mln)`
  4. `Traffic CAGR 2006-2026 (%)`
- **Визуалы:**
  1. *Line and Stacked Column Chart:* Ось X = `Dim_Calendar[Year]`, Столбцы = `Total Traffic (PB)`, Линия = `Global Avg Cost per 1GB ($)` (вторичная ось) — демонстрация обратной зависимости цены 1 ГБ и взрывного роста трафика.
  2. *Filled Map (Карта мира):* Location = `Dim_Country[Country_Name]`, Color saturation = `Avg Traffic Per User (GB/mo)`, Tooltip = `KAZ vs World Traffic Ratio`, `Total Traffic (PB)`.
  3. *Stacked Area Chart:* Ось X = `Dim_Calendar[Year]`, Legend = `Dim_Region[Region]`, Values = `Total Traffic (PB)`.
  4. *Top-10 Bar Chart:* Ось Y = `Dim_Country[Country_Name]` (Top 10 по `Total Traffic (PB)`), Ось X = `Total Traffic (PB)`.

---

## Страница 2. Kazakhstan & CIS Deep Dive (Казахстан и страны СНГ)
- **KPI-карточки (4 шт.):** `KAZ Traffic (PB)`, `KAZ Avg Traffic (GB/mo)`, `KAZ Cost per 1GB ($)`, `KAZ Share in CIS Traffic (%)`.
- **Визуалы:**
  1. *Line Chart:* Сравнение `Avg Traffic Per User (GB/mo)` Казахстана (`KAZ`) и среднемирового уровня по годам `2006–2026`.
  2. *Clustered Bar Chart (СНГ):* Ось Y = `Dim_Country[Country_Name]` (фильтр `Is_CIS = "CIS"`), Ось X = `Avg Traffic Per User (GB/mo)`.
  3. *Line Chart (Динамика СНГ):* Сравнение средних показателей по странам СНГ по годам `2006–2026`.

---

## Страница 3. Regional & Economic Drivers (ВВП, урбанизация, стоимость 1 ГБ)
- **KPI-карточки:** `Avg GDP per Capita ($)`, `Avg Internet Penetration (%)`, `Avg Download Speed (Mbps)`, `Digital Readiness Index`.
- **Визуалы:**
  1. *Scatter Chart:* X = `Avg GDP per Capita ($)`, Y = `Avg Traffic Per User (GB/mo)`, Size = `Total Mobile Internet Users (Mln)`, Legend = `Dim_Region[Region]`, Play Axis = `Dim_Calendar[Year]`.
  2. *Scatter Chart (Ценовая эластичность):* X = `Global Avg Cost per 1GB ($)`, Y = `Avg Traffic Per User (GB/mo)` (Log scale), Details = `Dim_Country[Country_Name]`.
  3. *Table:* Регионы с мерами `Region Traffic Share (%)`, `Avg Smartphone Penetration (%)`, `Digital Readiness Index` и условным форматированием.

---

## Страница 4. Network Generations & Tariffs (3G / 4G / 5G и тарифы)
- **KPI-карточки:** `Avg 3G Coverage (%)`, `Avg 4G Coverage (%)`, `Avg 5G Coverage (%)`, `Countries With 5G Count`, `Ultra-High Tier Share (%)`.
- **Визуалы:**
  1. *100% Stacked Bar Chart:* Ось X = `Dim_Calendar[Year]`, Legend = `Fact_Mobile_Usage[Dominant_Network]` (`2G`, `3G`, `4G`, `5G`), Values = `COUNTROWS(Fact_Mobile_Usage)`.
  2. *Line Chart (S-кривые внедрения):* Ось X = `Dim_Calendar[Year]`, Values = `Avg 3G Coverage (%)`, `Avg 4G Coverage (%)`, `Avg 5G Coverage (%)`.
  3. *Donut Chart:* Legend = `Fact_Mobile_Usage[Consumption_Tier]` (`Low`, `Medium`, `High`, `Ultra-High`), Values = `Total Traffic (PB)`.
  4. *Stacked Column Chart:* Тарифные пакеты `Tariff_Type` × `Tariff_Package` по `Total Traffic (PB)`.

---

## Страница 5. ML — Regression & Neural Network (Регрессия и MLP)
- **KPI-карточки:** `Reg Best R2 Score`, `Reg Best R2 Log Score`, `Reg Min RMSE (PB)`, `MLP Final Test Accuracy`, `MLP Overfit Gap`.
- **Визуалы:**
  1. *Scatter Chart (Actual vs Predicted):* Таблица `ML_01_Regression`, X = `Actual_Traffic_PB`, Y = `Predicted_Traffic_PB`, Legend = `Model` (`LinearRegression`, `Ridge`, `RandomForestRegressor`).
  2. *Clustered Column Chart:* Сравнение `R2_Test` и `R2_Log_Test` по 3 моделям регрессии.
  3. *Line Chart (Кривая обучения MLP):* Таблица `ML_08_NeuralNet`, X = `Epoch` (1–50), Values = `Train_Accuracy` vs `Test_Accuracy` (доказательство отсутствия переобучения).

---

## Страница 6. ML — Clustering & PCA (Сегментация стран и снижение размерности)
- **KPI-карточки:** `Cluster Silhouette Score`, `Cluster Countries Count`, `PCA Variance Explained 2PC (%)`.
- **Визуалы:**
  1. *Scatter Chart (PCA 2D):* Таблица `ML_06_PCA`, X = `PC1`, Y = `PC2`, Legend = `Consumption_Tier` (или `Region`), фильтр по `Year = 2024`.
  2. *Map (Кластеры стран 2024):* Таблица `ML_02_Clustering`, Location = `Country_Name`, Legend = `Cluster_Name`.
  3. *Table (Профили кластеров):* Строки = `Cluster_Name`, Значения = `Cluster Countries Count`, `Cluster Avg Traffic (GB/mo)`, `Average of GDP_per_capita_USD`, `Average of 5G_Coverage_Pct`, `Average of Cost_Per_1GB_USD`.

---

## Страница 7. ML — Classification, Naive Bayes & k-NN
- **KPI-карточки:** `Clf Best Accuracy`, `Clf Best F1 Weighted`, `NB Overall Accuracy`, `kNN Optimal k`, `kNN Best Accuracy`.
- **Визуалы:**
  1. *Clustered Bar Chart:* Сравнение моделей (`DecisionTree`, `LogisticRegression`, `GaussianNB`, `k-NN (optimal)`) по `Accuracy` и `F1_Weighted`.
  2. *Matrix (Confusion Matrix):* Таблица `ML_03_ConfusionMatrix`, Строки = `Actual_Class`, Столбцы = `Predicted_Class`, Значения = `CM Total Predictions` (+ тепловая шкала Conditional Formatting), срез по `Model`.
  3. *Line Chart (Подбор k для k-NN):* Таблица `ML_10_kNN`, X = `k` (3, 5, 7, 9), Values = `Accuracy`, `F1_Weighted`.

---

## Страница 8. ML — Time Series Forecast 2027–2034 (Прогноз до 2034 г.)
- **KPI-карточки:** `TS Actual GB` (2026), `TS ETS Forecast GB` (2034), `TS ARIMA Forecast GB` (2034), `TS Validation MAPE (%)`.
- **Визуалы:**
  1. *Line Chart (История + Прогноз):* Таблица `ML_05_TimeSeries`, X = `Dim_Calendar[Year]` (2006–2034), Values = `TS Actual GB`, `TS Moving Avg 3Y`, `TS ETS Forecast GB`, `TS ARIMA Forecast GB`. Срез `Scope` (`Kazakhstan (KAZ)` / `World Average`).
  2. *Table (Прогнозные значения 2027–2034):* Год, `ETS_Fitted_Or_Forecast`, `ARIMA_Fitted_Or_Forecast` для `KAZ` и `World`.

---

## Страница 9. ML — Anomaly Detection (Поиск аномалий COVID-19 и 4G/5G)
- **KPI-карточки:** `Anomalies Total Flagged`, `Anomalies IsoForest Count`, `Anomalies Statistical Count`, `Anomaly Rate (%)`.
- **Визуалы:**
  1. *Scatter Chart:* Таблица `ML_07_Anomalies`, X = `Year`, Y = `YoY_Traffic_Growth_Pct`, Legend = `Anomaly_Reason`.
  2. *Stacked Column Chart:* Количество аномалий по годам (`Year`) — ярко виден всплеск в **2020 году** (COVID-19).
  3. *Table (Список аномалий):* `Country_Name`, `Year`, `Avg_Traffic_Per_User_GB`, `YoY_Traffic_Growth_Pct`, `Z_Score_Traffic`, `Anomaly_Reason`.

---

## Страница 10. ML — Association Rules & Model Benchmark
- **KPI-карточки:** `Rules Total Count`, `Rules Max Lift`, `Rules Avg Confidence (%)`, `Benchmark Models Count`.
- **Визуалы:**
  1. *Scatter Chart (Apriori):* Таблица `ML_04_AssociationRules`, X = `Support`, Y = `Confidence`, Size = `Lift`, Details = `Rule_Text`.
  2. *Table (Топ ассоциативных правил):* `Rule_Text`, `Support`, `Confidence`, `Lift`, `Interpretation`.
  3. *Table (Сводный бенчмарк всех 10 методов ML):* Таблица `ML_00_Benchmark` — `Method_Group`, `Model_Name`, `Target`, `Primary_Metric_Name`, `Primary_Metric_Value`, `Secondary_Metric_Value`, `Extra_Info`.

---

## Страница 11. Strategic Action Plan (2026–2034 жж. шешімдер жоспары)
- **KPI-карточки:** `Strat Initiatives Count`, `Solver 5G Budget ($M)` (`$500M`), `TS ETS 2034 KAZ (GB)`, `TS ARIMA 2034 KAZ (GB)`.
- **Визуалы:**
  1. *Table (`Strat_Action_Plan`):* `Бағыт`, `Анықталған_мәселе_немесе_тәуекел`, `Ұсынылатын_шешім_іс_шара`, `Күтілетін_нәтиже_KPI`, `Мерзім`, `Басымдық`.
  2. *Line Chart (2026–2034):* Прогнозная траектория трафика Казахстана (`ETS` и `ARIMA`).
