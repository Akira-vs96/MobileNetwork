# 4-ТАРАУ / ГЛАВА 4. ПРИМЕНЕНИЕ 10 МЕТОДОВ MACHINE LEARNING И DATA MINING

Все 10 методов реализованы в едином пайплайне `src/ml/run_all_ml_models.py`, результаты записаны в `/output/ml_results/*.csv`.

## 4.1. Регрессия (`01_regression_results.csv`)
- **Цель:** прогноз годового объема трафика `Mobile_Data_Traffic_PB` (взят `log1p` при обучении с обратным преобразованием `expm1`).
- **Сравнение моделей (Test 20%):**
  - `LinearRegression`: $R^2 = 0.2643$ ($R^2_{\text{log}} = 0.9477$, MAE = 2203.34 ПБ)
  - `Ridge`: $R^2 = 0.2636$ ($R^2_{\text{log}} = 0.9477$, MAE = 2204.73 ПБ)
  - `RandomForestRegressor`: **$R^2 = 0.8055$** ($R^2_{\text{log}} = 0.9936$, MAE = 794.58 ПБ) — нелинейная модель существенно превосходит линейные за счет учета мультипликативного эффекта населения, ВВП и 4G/5G.

## 4.2. Кластеризация K-Means (`02_clustering_results.csv`)
- Выполнена сегментация **205 стран** (срез 2024 г.) на $k = 4$ кластера, **Silhouette Score = 0.3839**:
  - `Cluster 0: Emerging Mobile Markets` — низкое покрытие 4G/5G, высокая стоимость 1 ГБ, низкий трафик.
  - `Cluster 1: Developing 4G Markets` — активный рост 4G и доступный мобильный интернет.
  - `Cluster 2: Mature High-Traffic Markets` — высокая плотность пользователей, развитый 4G/5G (включая Казахстан).
  - `Cluster 3: Ultra-Digital 5G Leaders` — лидеры по 5G, ВВП и потреблению > 25–40 ГБ/мес.

## 4.3. Классификация (`03_classification_results.csv`, `03_confusion_matrix.csv`)
- **Цель:** предсказание категории потребления `Consumption_Tier` (`Low`, `Medium`, `High`, `Ultra-High`), Train/Test = 80/20.
- `DecisionTree`: Accuracy = **0.9152**, F1 (weighted) = **0.9152**.
- `LogisticRegression`: Accuracy = **0.9350**, Precision = 0.9366, Recall = 0.9350, F1 = **0.9350**.

## 4.4. Ассоциативные правила (`04_association_rules.csv`)
- Алгоритмом **Apriori** (`mlxtend`) найдены сильные правила (30 правил, **Max Lift = 5.8834**, средняя Confidence = **83.8%**):
  - Например: `[Has_5G + High_GDP] => [High_Download_Speed + UltraHigh_Traffic_User]` — подтверждает, что наличие 5G и высокого ВВП в разы повышает вероятность сверхвысокого потребления трафика.

## 4.5. Временные ряды и прогноз до 2034 г. (`05_timeseries_forecast.csv`)
- Построены модели **Holt-Winters Exponential Smoothing (damped trend)** и **ARIMA(1,2,1)** для Казахстана (`KAZ`) и среднемирового ряда (`World Average`).
- Валидация на тестовом отрезке 2023–2026 гг. показала **MAPE (KAZ) = 14.13%**.
- Прогноз на **8 будущих периодов (2027–2034 гг.)** демонстрирует устойчивый рост трафика на фоне дальнейшего снижения цены за 1 ГБ и расширения сетей 5G.

## 4.6. Снижение размерности PCA (`06_pca_results.csv`)
- После `StandardScaler` 10 числовых признаков сжаты до 2–3 главных компонент.
- **PC1 (51.68%) + PC2 (20.09%) = 71.77% объясненной дисперсии** (`PC3` = 9.09%), что позволяет наглядно визуализировать цифровое расслоение стран на 2D-плоскости.

## 4.7. Поиск аномалий (`07_anomalies_results.csv`)
- Сравнение статистического метода (`Z-score` / `IQR`) и ML-метода (`Isolation Forest`, contamination=4%):
  - `Isolation Forest` выявил **173 аномальных наблюдения**, совпадение со статистическим методом — **63 строки**.
  - Основные причины аномалий: всплеск трафика в **2020 г. (COVID-19 lockdown surge)** и резкие скачки при запуске сетей **4G/5G**.

## 4.8. Нейронные сети MLP (`08_neural_network_results.csv`)
- Многослойный перцептрон `MLPClassifier(64, 32)` обучен за 50 эпох:
  - `Train_Accuracy = 0.9312`, `Test_Accuracy = 0.9350` (`Overfit_Gap ≈ -0.0038`) — переобучение отсутствует.
  - `MLPRegressor(64, 32)` показал $R^2_{\text{log}} = 0.9952$.

## 4.9. Наивный Байес (`09_naive_bayes_results.csv`)
- `GaussianNB`: Accuracy = **0.9141**, Precision = 0.9183, Recall = 0.9141, F1 = **0.9141** (сопоставимо с `DecisionTree`, но уступает `LogisticRegression` и `MLP`).

## 4.10. k-ближайших соседей k-NN (`10_knn_comparison.csv`)
- Перебор $k \in \{3, 5, 7, 9\}$ после `StandardScaler`: оптимальное значение **$k = 9$** с Accuracy = **0.9141**.

## 4.11. Сводный бенчмарк (`00_models_benchmark.csv`)
Все 10 методов сведены в единую таблицу `00_models_benchmark.csv` для сравнения на Странице 10 дашборда Power BI.
