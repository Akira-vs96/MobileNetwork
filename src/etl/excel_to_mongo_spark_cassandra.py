# -*- coding: utf-8 -*-
"""
ЭТАП 3. ETL-пайплайн: Excel -> MongoDB -> Apache Spark -> Apache Cassandra -> проверка
Курсовой проект: «Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау» (2006–2026)

Запуск внутри контейнера ml-worker:
    python /workspace/src/etl/excel_to_mongo_spark_cassandra.py
"""
import json
import os
import time
from pathlib import Path

import pandas as pd
from cassandra.cluster import Cluster
from cassandra.query import BatchStatement, ConsistencyLevel
from pymongo import MongoClient
from pyspark.sql import SparkSession, Window
from pyspark.sql import functions as F

ROOT = Path(__file__).resolve().parents[2]
EXCEL_PATH = ROOT / "data" / "processed" / "master_mobile_internet_2006_2026.xlsx"
JSON_PATH = ROOT / "data" / "raw" / "itu_network_tariff_breakdown.json"
OUT_DIR = ROOT / "data" / "processed"

MONGO_URI = os.getenv("MONGO_URI", "mongodb://mongo:27017")
CASSANDRA_HOSTS = os.getenv("CASSANDRA_HOSTS", "cassandra").split(",")
SPARK_MASTER = os.getenv("SPARK_MASTER", "spark://spark-master:7077")
SPARK_DRIVER_HOST = os.getenv("SPARK_DRIVER_HOST", "ml-worker")


def load_excel_to_mongo():
    print("[1/4] Reading Excel & JSON -> loading into MongoDB (telecom_bigdata)...")
    df_master = pd.read_excel(EXCEL_PATH, sheet_name="Clean_Master_Data")
    df_kz = pd.read_excel(EXCEL_PATH, sheet_name="KZ_Regions")
    with open(JSON_PATH, encoding="utf-8") as f:
        net_docs = json.load(f)["records"]

    client = MongoClient(MONGO_URI, serverSelectionTimeoutMS=10000)
    db = client["telecom_bigdata"]

    # Заменяем коллекции идемпотентно
    for name in ["raw_mobile_usage", "network_tariff_docs", "kz_regions"]:
        db[name].drop()

    records_master = df_master.where(pd.notnull(df_master), None).to_dict("records")
    db["raw_mobile_usage"].insert_many(records_master, ordered=False)
    db["raw_mobile_usage"].create_index([("Country_Code", 1), ("Year", 1)], unique=True)

    db["network_tariff_docs"].insert_many(net_docs, ordered=False)
    db["network_tariff_docs"].create_index([("country_code", 1), ("year", 1)])

    records_kz = df_kz.where(pd.notnull(df_kz), None).to_dict("records")
    db["kz_regions"].insert_many(records_kz, ordered=False)

    print(f"  MongoDB loaded: raw_mobile_usage={db['raw_mobile_usage'].count_documents({})}, "
          f"network_tariff_docs={db['network_tariff_docs'].count_documents({})}, "
          f"kz_regions={db['kz_regions'].count_documents({})}")
    client.close()
    return df_master, df_kz


def transform_with_spark(df_master):
    print(f"[2/4] Transforming data with Apache Spark ({SPARK_MASTER})...")
    spark = (
        SparkSession.builder
        .appName("MobileInternetBigDataETL")
        .master(SPARK_MASTER)
        .config("spark.driver.host", SPARK_DRIVER_HOST)
        .config("spark.driver.bindAddress", "0.0.0.0")
        .config("spark.executor.memory", "1g")
        .config("spark.sql.shuffle.partitions", "8")
        .getOrCreate()
    )
    spark.sparkContext.setLogLevel("WARN")

    sdf = spark.createDataFrame(df_master)

    w_country = Window.partitionBy("Country_Code").orderBy("Year")
    sdf_clean = (
        sdf
        .withColumn("Prev_Traffic_PB", F.lag("Mobile_Data_Traffic_PB", 1).over(w_country))
        .withColumn(
            "YoY_Traffic_Growth_Pct",
            F.when((F.col("Prev_Traffic_PB").isNotNull()) & (F.col("Prev_Traffic_PB") > 0),
                   F.round((F.col("Mobile_Data_Traffic_PB") / F.col("Prev_Traffic_PB") - 1.0) * 100.0, 2))
            .otherwise(F.lit(0.0))
        )
        .withColumn(
            "Digital_Readiness_Index",
            F.round(
                0.35 * F.col("Internet_Users_Pct") / 100.0
                + 0.35 * F.col("4G_5G_Coverage_Pct") / 100.0
                + 0.30 * F.col("Smartphone_Penetration_Pct") / 100.0,
                4
            )
        )
        .drop("Prev_Traffic_PB")
    )

    sdf_reg = (
        sdf_clean.groupBy("Region", "Year")
        .agg(
            F.countDistinct("Country_Code").alias("Countries"),
            F.round(F.sum("Population_Mln"), 3).alias("Population_Mln"),
            F.round(F.sum("Mobile_Internet_Users_Mln"), 3).alias("Mobile_Internet_Users_Mln"),
            F.round(F.sum("Mobile_Data_Traffic_PB"), 3).alias("Total_Traffic_PB"),
            F.round(F.avg("Avg_Traffic_Per_User_GB"), 4).alias("Avg_Traffic_Per_User_GB"),
            F.round(F.avg("Cost_Per_1GB_USD"), 3).alias("Avg_Cost_Per_1GB_USD"),
            F.round(F.avg("4G_5G_Coverage_Pct"), 2).alias("Avg_4G_5G_Coverage_Pct"),
            F.round(F.avg("Digital_Readiness_Index"), 4).alias("Avg_Digital_Readiness_Index"),
        )
        .orderBy("Region", "Year")
    )

    pdf_clean = sdf_clean.toPandas()
    pdf_reg = sdf_reg.toPandas()
    spark.stop()

    print(f"  Spark output: clean_rows={len(pdf_clean)}, region_year_rows={len(pdf_reg)}")
    return pdf_clean, pdf_reg


def connect_cassandra(retries=15, delay=4):
    for attempt in range(1, retries + 1):
        try:
            cluster = Cluster(CASSANDRA_HOSTS, port=9042)
            session = cluster.connect()
            return cluster, session
        except Exception as e:
            print(f"  Waiting for Cassandra ({attempt}/{retries}): {e}")
            time.sleep(delay)
    raise RuntimeError("Could not connect to Cassandra")


def write_to_cassandra(pdf_clean, pdf_reg, df_kz):
    print("[3/4] Creating keyspace mobile_analytics & writing tables to Apache Cassandra...")
    cluster, session = connect_cassandra()

    session.execute("""
        CREATE KEYSPACE IF NOT EXISTS mobile_analytics
        WITH replication = {'class': 'SimpleStrategy', 'replication_factor': 1}
    """)
    session.set_keyspace("mobile_analytics")

    session.execute("DROP TABLE IF EXISTS mobile_usage_ts")
    session.execute("""
        CREATE TABLE mobile_usage_ts (
            country_code text,
            year int,
            country_name text,
            region text,
            income_group text,
            is_cis text,
            population double,
            gdp_per_capita_usd double,
            mobile_subs_per100 double,
            internet_users_pct double,
            fixed_broadband_per100 double,
            urban_pop_pct double,
            smartphone_penetration_pct double,
            cov_3g_pct double,
            cov_4g_pct double,
            cov_5g_pct double,
            cov_4g_5g_pct double,
            avg_download_speed_mbps double,
            cost_per_1gb_usd double,
            mobile_internet_users_mln double,
            avg_traffic_per_user_gb double,
            mobile_data_traffic_pb double,
            yoy_traffic_growth_pct double,
            digital_readiness_index double,
            consumption_tier text,
            dominant_network text,
            tariff_type text,
            tariff_package text,
            PRIMARY KEY ((country_code), year)
        ) WITH CLUSTERING ORDER BY (year ASC)
    """)

    session.execute("DROP TABLE IF EXISTS region_year_summary")
    session.execute("""
        CREATE TABLE region_year_summary (
            region text,
            year int,
            countries int,
            population_mln double,
            mobile_internet_users_mln double,
            total_traffic_pb double,
            avg_traffic_per_user_gb double,
            avg_cost_per_1gb_usd double,
            avg_4g_5g_coverage_pct double,
            avg_digital_readiness_index double,
            PRIMARY KEY ((region), year)
        ) WITH CLUSTERING ORDER BY (year ASC)
    """)

    session.execute("DROP TABLE IF EXISTS kz_regions_ts")
    session.execute("""
        CREATE TABLE kz_regions_ts (
            region text,
            year int,
            subscribers_k double,
            traffic_tb double,
            avg_traffic_gb double,
            PRIMARY KEY ((region), year)
        ) WITH CLUSTERING ORDER BY (year ASC)
    """)

    ins_usage = session.prepare("""
        INSERT INTO mobile_usage_ts (
            country_code, year, country_name, region, income_group, is_cis,
            population, gdp_per_capita_usd, mobile_subs_per100, internet_users_pct,
            fixed_broadband_per100, urban_pop_pct, smartphone_penetration_pct,
            cov_3g_pct, cov_4g_pct, cov_5g_pct, cov_4g_5g_pct,
            avg_download_speed_mbps, cost_per_1gb_usd, mobile_internet_users_mln,
            avg_traffic_per_user_gb, mobile_data_traffic_pb, yoy_traffic_growth_pct,
            digital_readiness_index, consumption_tier, dominant_network, tariff_type, tariff_package
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """)

    batch = BatchStatement(consistency_level=ConsistencyLevel.ONE)
    for i, r in pdf_clean.iterrows():
        batch.add(ins_usage, (
            str(r["Country_Code"]), int(r["Year"]), str(r["Country_Name"]),
            str(r["Region"]), str(r["Income_Group"]), str(r["Is_CIS"]),
            float(r["Population"]), float(r["GDP_per_capita_USD"]), float(r["Mobile_Subs_per100"]),
            float(r["Internet_Users_Pct"]), float(r["Fixed_Broadband_per100"]), float(r["Urban_Pop_Pct"]),
            float(r["Smartphone_Penetration_Pct"]), float(r["3G_Coverage_Pct"]), float(r["4G_Coverage_Pct"]),
            float(r["5G_Coverage_Pct"]), float(r["4G_5G_Coverage_Pct"]), float(r["Avg_Download_Speed_Mbps"]),
            float(r["Cost_Per_1GB_USD"]), float(r["Mobile_Internet_Users_Mln"]),
            float(r["Avg_Traffic_Per_User_GB"]), float(r["Mobile_Data_Traffic_PB"]),
            float(r["YoY_Traffic_Growth_Pct"]), float(r["Digital_Readiness_Index"]),
            str(r["Consumption_Tier"]), str(r["Dominant_Network"]),
            str(r["Tariff_Type"]), str(r["Tariff_Package"])
        ))
        if (i + 1) % 20 == 0:
            session.execute(batch)
            batch.clear()
    if len(batch) > 0:
        session.execute(batch)

    ins_reg = session.prepare("""
        INSERT INTO region_year_summary (
            region, year, countries, population_mln, mobile_internet_users_mln,
            total_traffic_pb, avg_traffic_per_user_gb, avg_cost_per_1gb_usd,
            avg_4g_5g_coverage_pct, avg_digital_readiness_index
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """)
    for _, r in pdf_reg.iterrows():
        session.execute(ins_reg, (
            str(r["Region"]), int(r["Year"]), int(r["Countries"]),
            float(r["Population_Mln"]), float(r["Mobile_Internet_Users_Mln"]),
            float(r["Total_Traffic_PB"]), float(r["Avg_Traffic_Per_User_GB"]),
            float(r["Avg_Cost_Per_1GB_USD"]), float(r["Avg_4G_5G_Coverage_Pct"]),
            float(r["Avg_Digital_Readiness_Index"])
        ))

    ins_kz = session.prepare("""
        INSERT INTO kz_regions_ts (region, year, subscribers_k, traffic_tb, avg_traffic_gb)
        VALUES (?, ?, ?, ?, ?)
    """)
    for _, r in df_kz.iterrows():
        session.execute(ins_kz, (
            str(r["Регион"]), int(r["Год"]),
            float(r["Абоненты_с_доступом_в_интернет_тыс"]),
            float(r["Объем_мобильного_трафика_ТБ"]),
            float(r["Средний_трафик_на_абонента_ГБ_мес"])
        ))

    # Проверка чтения из Cassandra + экспорт
    cnt_usage = session.execute("SELECT count(*) FROM mobile_usage_ts").one()[0]
    cnt_reg = session.execute("SELECT count(*) FROM region_year_summary").one()[0]
    cnt_kz = session.execute("SELECT count(*) FROM kz_regions_ts").one()[0]
    print(f"  Cassandra verified: mobile_usage_ts={cnt_usage}, region_year_summary={cnt_reg}, kz_regions_ts={cnt_kz}")

    rows = session.execute("SELECT * FROM mobile_usage_ts")
    df_out = pd.DataFrame(list(rows))
    df_out.to_csv(OUT_DIR / "cassandra_mobile_usage_verified.csv", index=False, encoding="utf-8-sig")

    kaz_sample = session.execute(
        "SELECT year, avg_traffic_per_user_gb, mobile_data_traffic_pb, yoy_traffic_growth_pct "
        "FROM mobile_usage_ts WHERE country_code='KAZ' AND year >= 2020"
    )
    print("[4/4] Sample query from Cassandra (KAZ >= 2020):")
    for row in kaz_sample:
        print(f"  {row.year}: {row.avg_traffic_per_user_gb:.2f} GB/mo | {row.mobile_data_traffic_pb:.1f} PB | YoY={row.yoy_traffic_growth_pct:+.1f}%")

    cluster.shutdown()


def main():
    df_master, df_kz = load_excel_to_mongo()
    pdf_clean, pdf_reg = transform_with_spark(df_master)
    write_to_cassandra(pdf_clean, pdf_reg, df_kz)
    print("ETL pipeline finished successfully.")


if __name__ == "__main__":
    main()
