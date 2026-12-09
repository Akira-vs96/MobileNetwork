# 3-ТАРАУ / ГЛАВА 3. BIG DATA ИНФРАСТРУКТУРА: DOCKER, MONGODB, APACHE SPARK И APACHE CASSANDRA

## 3.1. Контейнерная архитектура (`docker/docker-compose.yml`)
Для воспроизводимого развертывания Big Data стека создан `docker-compose.yml` со следующими сервисами:
- **`mongo` (`mongo:latest`, порт `27017`):** документная NoSQL СУБД (база `telecom_bigdata`).
- **`cassandra` (`cassandra:4.1`, порт `9042`):** распределенная колоночная СУБД (Keyspace `mobile_analytics`, `MobileAnalyticsCluster`).
- **`spark-master` & `spark-worker` (`PySpark 3.5.3` + OpenJDK 17, порты `7077`, `8080`, `8081`):** кластер распределенных вычислений.
- **`ml-worker` (Python 3.10):** вычислительный узел с библиотеками `pymongo`, `cassandra-driver`, `pyspark`, `scikit-learn`, `mlxtend`, `statsmodels`, `openpyxl`.

## 3.2. Поток данных ETL (`src/etl/excel_to_mongo_spark_cassandra.py`)
1. **Excel / JSON → MongoDB:**
   - Лист `Clean_Master_Data` (4 305 документов) загружается в коллекцию `raw_mobile_usage` с уникальным индексом `(Country_Code, Year)`.
   - Вложенные JSON-документы по типам сетей (2G/3G/4G/5G) и тарифам (4 452 документа) загружаются в `network_tariff_docs`.
   - Региональные данные РК (420 документов) — в `kz_regions`.
2. **MongoDB → Apache Spark:**
   - Spark вычисляет годовой темп прироста трафика `YoY_Traffic_Growth_Pct` через оконную функцию `Window.partitionBy("Country_Code").orderBy("Year")`, а также композитный индекс цифровой готовности `Digital_Readiness_Index`.
   - Выполняется распределенная группировка `region_year_summary` по `(Region, Year)`.
3. **Apache Spark → Apache Cassandra:**
   - Создается Keyspace `mobile_analytics` и таблицы `mobile_usage_ts` (`PRIMARY KEY ((country_code), year)`), `region_year_summary` и `kz_regions_ts`.
   - После выполнения всех 10 ML-методов их итоговые таблицы также записываются в Cassandra (`ml_00_models_benchmark` ... `ml_10_knn_comparison`) и экспортируются в `/output/ml_results/*.csv`.
