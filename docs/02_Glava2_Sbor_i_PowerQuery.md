# 2-ТАРАУ / ГЛАВА 2. СБОР ДАННЫХ И ПОДГОТОВКА В POWER QUERY / EXCEL

## 2.1. Описание источников данных (2006–2026 гг.)
Скрипт `src/etl/download_datasets.py` автоматически собирает и объединяет данные из четырех разноформатных источников:
1. **World Bank REST API — `IT.CEL.SETS.P2` (`wb_mobile_subscriptions_per100.csv`):** плотность абонентов сотовой связи на 100 человек (формат CSV, long).
2. **World Bank REST API — `IT.NET.USER.ZS` (`wb_internet_users_pct.xlsx`):** доля пользователей интернета в % от населения (формат XLSX, wide-таблица с годами в столбцах).
3. **World Bank REST API — `NY.GDP.PCAP.CD` и `SP.POP.TOTL` (`wb_gdp_population.csv`):** ВВП на душу населения и численность населения (формат CSV, stacked). Дополнительно загружены `IT.NET.BBND.P2` (проводной ШПД) и `SP.URB.TOTL.IN.ZS` (урбанизация).
4. **ITU DataHub / БНС АСПиР РК (синтезированная и калиброванная панель):** `itu_mobile_traffic_synth.xlsx` (листы `Traffic_2006_2015` и `Traffic_2016_2026`), полуструктурированный `itu_network_tariff_breakdown.json` и региональный срез РК `kz_regions_stat_gov_synth.xlsx` / `.pdf`.

Итоговый очищенный массив (`Clean_Master_Data`) содержит **4 305 строк и 38 столбцов** по **205 странам** мира за **2006–2026 гг.**

## 2.2. Преобразования Power Query (M Language)
В файле `powerbi/power_query_steps.md` описан полный M-код:
- Импорт из 3+ форматов (`Json.Document`, `Csv.Document`, `Excel.Workbook`).
- `Table.UnpivotOtherColumns` для широкой таблицы интернет-пользователей и `Table.Pivot` для стекового файла ВВП/населения.
- `Table.Combine` (`Append Queries`) для объединения периодов `2006–2015` и `2016–2026`.
- `Table.SplitColumn` для разделения `Tariff_Plan` на `Tariff_Type` и `Tariff_Package`.
- `Table.NestedJoin` (`Merge Queries`) по `Country_Code` и `Year`, `Table.FillDown` / `Table.FillUp`, удаление `null` и дубликатов.
- `Conditional Column` (`Consumption_Tier`: `Low`, `Medium`, `High`, `Ultra-High`) и `Table.Group` (`Group By` по регионам и годам — 147 агрегированных строк).

## 2.3. Аналитика на живых формулах Excel (`Excel_Formulas_Stats`)
В книге `data/processed/master_mobile_internet_2006_2026.xlsx` реализован лист `Excel_Formulas_Stats` с автоматическим пересчетом:
- Описательная статистика: `SUM`, `AVERAGE`, `MIN`, `MAX`, `MEDIAN`, `COUNT`, `STDEV.S`, `VAR.S`, `PERCENTILE.INC`, `QUARTILE.INC`.
- Условная агрегация: `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`, `IF`, `IFS`, `IFERROR`.
- Интерактивный поиск: `XLOOKUP` и `INDEX/MATCH` по ключу `Country_Code_Year`.
- Корреляционно-регрессионный анализ и прогноз в Excel: `CORREL`, `SLOPE`, `INTERCEPT`, `LINEST`, `RSQ`, `FORECAST.LINEAR`, `FORECAST.ETS`, `GROWTH`.
