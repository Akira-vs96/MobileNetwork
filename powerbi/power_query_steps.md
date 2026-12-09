# Пошаговая инструкция Power Query (M Language) для Excel и Power BI

Данный документ описывает полный воспроизводимый пайплайн подготовки данных в **Power Query (Get & Transform Data)** на языке **M** из разнородных источников (`CSV`, `XLSX`, `JSON`).

> **Важно:** перед выполнением замените путь `C:\Users\anura\Downloads\BIGDATA A` на ваш локальный путь к папке проекта (или используйте параметр `pProjectRoot` в Power Query).

---

## Шаг 0. Создание параметра пути `pProjectRoot`
1. В Excel откройте **Данные (Data) → Получить данные (Get Data) → Запустить редактор Power Query (Launch Power Query Editor)**.
2. **Главная (Home) → Управление параметрами (Manage Parameters) → Создать параметр (New Parameter)**.
3. Имя: `pProjectRoot`, Тип: `Текст (Text)`, Текущее значение: `C:\Users\anura\Downloads\BIGDATA A`.

---

## Шаг 1. Импорт справочника стран (JSON) — `Q1_Countries`
**Источник:** `data\raw\wb_countries_metadata.json`  
**Операции:** Импорт JSON → Преобразование в таблицу → Разворачивание столбцов → Удаление агрегатов → `Trim` → Удаление дубликатов.

```powerquery
let
    Source = Json.Document(File.Contents(pProjectRoot & "\data\raw\wb_countries_metadata.json")),
    ToTable = Table.FromList(Source, Splitter.SplitByNothing(), null, null, ExtraValues.Error),
    Expanded = Table.ExpandRecordColumn(ToTable, "Column1", 
        {"Country_Code", "ISO2", "Country_Name", "Region", "Income_Group", "Capital_City", "Longitude", "Latitude"},
        {"Country_Code", "ISO2", "Country_Name", "Region", "Income_Group", "Capital_City", "Longitude", "Latitude"}),
    ChangedTypes = Table.TransformColumnTypes(Expanded, {
        {"Country_Code", type text}, {"ISO2", type text}, {"Country_Name", type text},
        {"Region", type text}, {"Income_Group", type text}, {"Capital_City", type text},
        {"Longitude", type number}, {"Latitude", type number}
    }),
    Trimmed = Table.TransformColumns(ChangedTypes, {
        {"Country_Code", Text.Trim, type text},
        {"Country_Name", Text.Trim, type text},
        {"Region", Text.Trim, type text},
        {"Income_Group", Text.Trim, type text}
    }),
    FilteredRealCountries = Table.SelectRows(Trimmed, each ([Region] <> "Aggregates" and [Region] <> null and [Region] <> "")),
    RemovedDuplicates = Table.Distinct(FilteredRealCountries, {"Country_Code"})
in
    RemovedDuplicates
```

---

## Шаг 2. Импорт абонентов сотовой связи (CSV) — `Q2_MobileSubs`
**Источник:** `data\raw\wb_mobile_subscriptions_per100.csv`  
**Операции:** Импорт CSV → Повышение заголовков → Изменение типов → Удаление ошибок и `null` → Фильтр лет (2006–2026) → Удаление дубликатов.

```powerquery
let
    Source = Csv.Document(File.Contents(pProjectRoot & "\data\raw\wb_mobile_subscriptions_per100.csv"),
        [Delimiter=",", Columns=4, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    ChangedTypes = Table.TransformColumnTypes(PromotedHeaders, {
        {"Country_Code", type text}, {"Country_Name", type text},
        {"Year", Int64.Type}, {"Mobile_Subs_per100", type number}
    }, "en-US"),
    RemovedErrors = Table.RemoveRowsWithErrors(ChangedTypes, {"Year", "Mobile_Subs_per100"}),
    FilteredYears = Table.SelectRows(RemovedErrors, each [Year] >= 2006 and [Year] <= 2026),
    RemovedDuplicates = Table.Distinct(FilteredYears, {"Country_Code", "Year"})
in
    RemovedDuplicates
```

---

## Шаг 3. Импорт пользователей интернета (Excel, Wide -> Unpivot) — `Q3_InternetUsers`
**Источник:** `data\raw\wb_internet_users_pct.xlsx` (лист `Data`)  
**Операции:** Импорт Excel → Навигация к листу `Data` → **Отмена свертывания других столбцов (Unpivot Other Columns)** → Переименование `Attribute` -> `Year` → Изменение типов.

```powerquery
let
    Source = Excel.Workbook(File.Contents(pProjectRoot & "\data\raw\wb_internet_users_pct.xlsx"), null, true),
    DataSheet = Source{[Item="Data", Kind="Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(DataSheet, [PromoteAllScalars=true]),
    Unpivoted = Table.UnpivotOtherColumns(PromotedHeaders, {"Country_Code", "Country_Name"}, "Year", "Internet_Users_Pct"),
    ChangedTypes = Table.TransformColumnTypes(Unpivoted, {
        {"Country_Code", type text}, {"Year", Int64.Type}, {"Internet_Users_Pct", type number}
    }, "en-US"),
    RemovedErrors = Table.RemoveRowsWithErrors(ChangedTypes, {"Year", "Internet_Users_Pct"}),
    RemovedDuplicates = Table.Distinct(RemovedErrors, {"Country_Code", "Year"})
in
    RemovedDuplicates
```

---

## Шаг 4. Импорт ВВП и населения (CSV, Stacked -> Pivot) — `Q4_GdpPopulation`
**Источник:** `data\raw\wb_gdp_population.csv`  
**Операции:** Импорт CSV → Удаление лишнего столбца `Indicator_Name` → **Сведение столбца (Pivot Column)** по `Indicator_Code` → Переименование столбцов.

```powerquery
let
    Source = Csv.Document(File.Contents(pProjectRoot & "\data\raw\wb_gdp_population.csv"),
        [Delimiter=",", Columns=6, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    RemovedCols = Table.RemoveColumns(PromotedHeaders, {"Indicator_Name", "Country_Name"}),
    ChangedTypes = Table.TransformColumnTypes(RemovedCols, {
        {"Country_Code", type text}, {"Indicator_Code", type text},
        {"Year", Int64.Type}, {"Value", type number}
    }, "en-US"),
    Pivoted = Table.Pivot(ChangedTypes, List.Distinct(ChangedTypes[Indicator_Code]), "Indicator_Code", "Value", List.First),
    Renamed = Table.RenameColumns(Pivoted, {
        {"NY.GDP.PCAP.CD", "GDP_per_capita_USD"},
        {"SP.POP.TOTL", "Population"}
    }),
    RemovedDuplicates = Table.Distinct(Renamed, {"Country_Code", "Year"})
in
    RemovedDuplicates
```

---

## Шаг 5. Импорт трафика и объединение листов (`Append Queries`) — `Q5_Traffic`
**Источник:** `data\raw\itu_mobile_traffic_synth.xlsx` (листы `Traffic_2006_2015` и `Traffic_2016_2026`)  
**Операции:** Импорт двух таблиц → **Добавление запросов (Append Queries)** → **Разделение столбца по разделителю (Split Column by Delimiter `|`)** на `Tariff_Type` и `Tariff_Package`.

```powerquery
let
    Source = Excel.Workbook(File.Contents(pProjectRoot & "\data\raw\itu_mobile_traffic_synth.xlsx"), null, true),
    Sheet1 = Table.PromoteHeaders(Source{[Item="Traffic_2006_2015", Kind="Sheet"]}[Data], [PromoteAllScalars=true]),
    Sheet2 = Table.PromoteHeaders(Source{[Item="Traffic_2016_2026", Kind="Sheet"]}[Data], [PromoteAllScalars=true]),
    Appended = Table.Combine({Sheet1, Sheet2}),
    SplitTariff = Table.SplitColumn(Appended, "Tariff_Plan", Splitter.SplitTextByDelimiter("|", QuoteStyle.Csv), {"Tariff_Type", "Tariff_Package"}),
    RemovedNote = Table.RemoveColumns(SplitTariff, {"Source_Note"}),
    ChangedTypes = Table.TransformColumnTypes(RemovedNote, {
        {"Country_Code", type text}, {"Year", Int64.Type},
        {"Mobile_Internet_Users_Mln", type number}, {"Mobile_Data_Traffic_PB", type number},
        {"Avg_Traffic_Per_User_GB", type number}, {"4G_5G_Coverage_Pct", type number},
        {"3G_Coverage_Pct", type number}, {"4G_Coverage_Pct", type number}, {"5G_Coverage_Pct", type number},
        {"Smartphone_Penetration_Pct", type number}, {"Cost_Per_1GB_USD", type number},
        {"Avg_Download_Speed_Mbps", type number}, {"Dominant_Network", type text},
        {"Tariff_Type", type text}, {"Tariff_Package", type text},
        {"Launch_4G_Year", Int64.Type}, {"Launch_5G_Year", Int64.Type}
    }, "en-US")
in
    ChangedTypes
```

---

## Шаг 6. Мастер-таблица (`Merge Queries`, `Fill Down`, `Conditional Column`) — `Clean_Master_Data`
**Операции:**
1. `Merge Queries` (Inner Join) с `Q1_Countries` по `Country_Code`.
2. `Merge Queries` (Left Outer Join) с `Q2_MobileSubs`, `Q3_InternetUsers`, `Q4_GdpPopulation` по составному ключу `(Country_Code, Year)`.
3. Сортировка по `(Country_Code, Year)` и `Table.FillDown` / `Table.FillUp` для заполнения пропусков последних лет World Bank.
4. Удаление строк с `null` в ключевых показателях.
5. Объединение столбцов (`Merge Columns`): `Key = Country_Code & "_" & Text.From(Year)` и `Country_Label = Country_Name & " (" & Country_Code & ")"`.
6. Создание условного столбца (`Conditional Column`) **`Consumption_Tier`**:
   - `< 1` ГБ/мес → `Low`
   - `< 5` ГБ/мес → `Medium`
   - `< 15` ГБ/мес → `High`
   - иначе → `Ultra-High`

```powerquery
let
    Base = Q5_Traffic,
    MergeCountries = Table.NestedJoin(Base, {"Country_Code"}, Q1_Countries, {"Country_Code"}, "C", JoinKind.Inner),
    ExpandCountries = Table.ExpandTableColumn(MergeCountries, "C", {"Country_Name", "Region", "Income_Group", "Capital_City", "Latitude", "Longitude"}),
    MergeSubs = Table.NestedJoin(ExpandCountries, {"Country_Code", "Year"}, Q2_MobileSubs, {"Country_Code", "Year"}, "S", JoinKind.LeftOuter),
    ExpandSubs = Table.ExpandTableColumn(MergeSubs, "S", {"Mobile_Subs_per100"}),
    MergeNet = Table.NestedJoin(ExpandSubs, {"Country_Code", "Year"}, Q3_InternetUsers, {"Country_Code", "Year"}, "N", JoinKind.LeftOuter),
    ExpandNet = Table.ExpandTableColumn(MergeNet, "N", {"Internet_Users_Pct"}),
    MergeGDP = Table.NestedJoin(ExpandNet, {"Country_Code", "Year"}, Q4_GdpPopulation, {"Country_Code", "Year"}, "G", JoinKind.LeftOuter),
    ExpandGDP = Table.ExpandTableColumn(MergeGDP, "G", {"GDP_per_capita_USD", "Population"}),
    Sorted = Table.Sort(ExpandGDP, {{"Country_Code", Order.Ascending}, {"Year", Order.Ascending}}),
    GroupedFill = Table.Group(Sorted, {"Country_Code"}, {{"AllRows", each Table.FillUp(Table.FillDown(_, {"Mobile_Subs_per100", "Internet_Users_Pct", "GDP_per_capita_USD", "Population"}), {"Mobile_Subs_per100", "Internet_Users_Pct", "GDP_per_capita_USD", "Population"}), type table}}),
    Combined = Table.Combine(GroupedFill[AllRows]),
    FilteredNulls = Table.SelectRows(Combined, each [Mobile_Subs_per100] <> null and [Internet_Users_Pct] <> null and [GDP_per_capita_USD] <> null and [Population] <> null and [Mobile_Data_Traffic_PB] <> null),
    AddedKey = Table.AddColumn(FilteredNulls, "Key", each [Country_Code] & "_" & Text.From([Year]), type text),
    AddedLabel = Table.AddColumn(AddedKey, "Country_Label", each [Country_Name] & " (" & [Country_Code] & ")", type text),
    AddedTier = Table.AddColumn(AddedLabel, "Consumption_Tier", each
        if [Avg_Traffic_Per_User_GB] < 1 then "Low"
        else if [Avg_Traffic_Per_User_GB] < 5 then "Medium"
        else if [Avg_Traffic_Per_User_GB] < 15 then "High"
        else "Ultra-High", type text)
in
    AddedTier
```

---

## Шаг 7. Группировка по регионам и годам (`Group By`) — `Group_By_Summary`
**Операции:** `Transform → Group By` по `Region` и `Year` с расчетом числа стран, суммарного трафика и средних показателей.

```powerquery
let
    Source = Clean_Master_Data,
    Grouped = Table.Group(Source, {"Region", "Year"}, {
        {"Countries", each Table.RowCount(_), Int64.Type},
        {"Total_Traffic_PB", each List.Sum([Mobile_Data_Traffic_PB]), type number},
        {"Avg_Traffic_Per_User_GB", each List.Average([Avg_Traffic_Per_User_GB]), type number},
        {"Avg_Internet_Users_Pct", each List.Average([Internet_Users_Pct]), type number},
        {"Avg_Cost_Per_1GB_USD", each List.Average([Cost_Per_1GB_USD]), type number},
        {"Avg_GDP_per_capita_USD", each List.Average([GDP_per_capita_USD]), type number}
    }),
    Sorted = Table.Sort(Grouped, {{"Region", Order.Ascending}, {"Year", Order.Ascending}})
in
    Sorted
```
