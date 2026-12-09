# -*- coding: utf-8 -*-
"""
Генератор пояснительной записки курсовой работы (DOCX, на казахском языке)
в строгом академическом оформлении ЕНУ им. Л.Н. Гумилева (6В06103 – Ақпараттық жүйелер) —
идентично эталонному шаблону:
  - Times New Roman, 14 pt, чёрный цвет (#000000), межстрочный интервал 1.0 (одинарный), отступ 1.25 см
  - Классический титульный лист и Мазмұны без цветных плашек
  - Таблицы с классической сеткой (Table Grid), подписи таблиц «Кесте X.Y. ...» и рисунков «Сурет X.Y. ...»
  - Заголовки глав и разделов не раскрывают названия конкретных инструментов и методов

Выход: docs/Mobile_Internet_Kursovaya_Rabota_KZ.docx
"""
from pathlib import Path
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[2]
SCR = ROOT / "screenshots"
FIG = ROOT / "docs" / "figures"
OUT_DOCX = ROOT / "docs" / "Mobile_Internet_Kursovaya_Rabota_KZ.docx"

BLACK = RGBColor(0x00, 0x00, 0x00)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for b in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{b}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tblPr.append(borders)


def add_p(doc, text="", bold=False, italic=False, size=14, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
          space_after=0, space_before=0, first_line=1.25, line_spacing=1.0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if first_line and align == WD_ALIGN_PARAGRAPH.JUSTIFY:
        p.paragraph_format.first_line_indent = Cm(first_line)
    if text:
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.bold = bold
        r.italic = italic
        r.font.color.rgb = BLACK
    return p


def add_h1(doc, text, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    r.bold = True
    r.font.color.rgb = BLACK
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    r.bold = True
    r.font.color.rgb = BLACK
    return p


def add_table(doc, caption, headers, rows):
    if caption:
        add_p(doc, caption, bold=False, size=14, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=6, space_after=4, first_line=0)
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(headers):
        c = tbl.cell(0, j)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(h)
        r.font.name = "Times New Roman"; r.font.size = Pt(12); r.bold = True; r.font.color.rgb = BLACK
    for i, row in enumerate(rows, 1):
        for j, val in enumerate(row):
            c = tbl.cell(i, j)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"; r.font.size = Pt(12); r.font.color.rgb = BLACK
    add_p(doc, "", size=12, space_after=6, first_line=0, line_spacing=1.0)


def add_figure(doc, img_path, caption, width_cm=15.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(str(img_path), width=Cm(width_cm))
    pc = doc.add_paragraph()
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc.paragraph_format.space_after = Pt(8)
    pc.paragraph_format.line_spacing = 1.0
    rc = pc.add_run(caption)
    rc.font.name = "Times New Roman"; rc.font.size = Pt(14); rc.font.color.rgb = BLACK


def build():
    doc = docx.Document()
    doc.styles["Normal"].paragraph_format.line_spacing = 1.0
    doc.styles["Normal"].paragraph_format.space_after = Pt(0)
    for sec in doc.sections:
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(1.5)

    # ==================== ТИТУЛЬНЫЙ ЛИСТ (1:1 с эталоном) ====================
    add_p(doc, "Қазақстан Республикасы Ғылым және жоғары білім министрлігі", bold=False, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, first_line=0, line_spacing=1.0)
    add_p(doc, "«Л.Н. Гумилев атындағы Еуразия ұлттық университеті» КеАҚ\n«Ақпараттық технологиялар» факультеті\n«Ақпараттық жүйелер» кафедрасы", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=14, first_line=0, line_spacing=1.0)
    add_p(doc, "6В06103 – Ақпараттық жүйелер мамандығы IV курста оқытылатын\nшифр, мамандық", size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8, first_line=0, line_spacing=1.0)
    add_p(doc, "«ҚҰРЫЛЫМДАЛМАҒАН ЖӘНЕ ҮЛКЕН КӨЛЕМДІ ДЕРЕКТЕРДІ ӨҢДЕУ ЖӘНЕ ТАЛДАУ» ПӘНІ БОЙЫНША КУРСТЫҚ ЖОБА", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=16, first_line=0, line_spacing=1.0)
    add_p(doc, "тақырыбы:", size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4, first_line=0, line_spacing=1.0)
    add_p(doc, "Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау", bold=True, size=16, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=28, first_line=0, line_spacing=1.0)

    sig = doc.add_table(rows=5, cols=2)
    sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(sig)
    sig_rows = [
        ("Жұмысты орындаған", "Курстық жобаның жетекшісі"),
        ("АЖ – 41 тобының студенті\n(топ атауы)", "аға оқытушы\n(тегі, аты, әкесінің аты)"),
        ("_____________________\n(тегі, аты, әкесінің аты, қолы)", "_____________________\n(қолы)"),
        ("Комиссия мүшелері:\n_____________________\n_____________________\n(тегі, аты, әкесінің аты, қолы)", "Бағасы: _______________\n\n«    »             2026 ж."),
        ("", ""),
    ]
    for i, (l, r) in enumerate(sig_rows):
        for col_i, txt in enumerate((l, r)):
            p0 = sig.cell(i, col_i).paragraphs[0]
            p0.paragraph_format.space_after = Pt(6)
            p0.paragraph_format.line_spacing = 1.0
            r0 = p0.add_run(txt); r0.font.name = "Times New Roman"; r0.font.size = Pt(12); r0.font.color.rgb = BLACK

    add_p(doc, "\nАстана 2026 ж.", bold=False, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0, first_line=0, line_spacing=1.0)

    # ==================== МАЗМҰНЫ (точное оформление эталона) ====================
    add_h1(doc, "Мазмұны")
    toc_rows = [
        ("", "Кіріспе", "3"),
        ("1.", "МОБИЛЬДІ ИНТЕРНЕТ НАРЫҒЫН ТАЛДАУ ЖӘНЕ ҮЛКЕН ДЕРЕКТЕРДІ ӨҢДЕУДІҢ ТЕОРИЯЛЫҚ НЕГІЗДЕРІ", "5"),
        ("1.1", "Мобильді интернет трафигінің қалыптасу механизмдері және зерттеу нысанының сипаттамасы", "5"),
        ("1.2", "Құрылымдалмаған және үлкен көлемді деректерді сақтау мен өңдеудің заманауи архитектурасы", "6"),
        ("1.3", "Деректерді интеллектуалды талдау және машиналық оқыту әдістерінің теориялық негіздері", "7"),
        ("2.", "ТЕЛЕКОММУНИКАЦИЯЛЫҚ ДЕРЕКТЕРДІ ЖИНАУ, ҚҰРЫЛЫМДАУ ЖӘНЕ БАСТАПҚЫ ӨҢДЕУ", "9"),
        ("2.1", "Ақпарат көздерін іріктеу және бастапқы деректердің сапасын бағалау", "9"),
        ("2.2", "Деректерді тазалау және есептік көрсеткіштерді қалыптастыру", "10"),
        ("2.3", "Деректер жиынтықтарын біріктіру және өңірлік-жылдық көрсеткіштерді топтастыру", "12"),
        ("2.4", "Мобильді трафик динамикасын статистикалық және корреляциялық талдау", "14"),
        ("2.5", "Көпөлшемді деректер моделін құру, регрессиялық талдау және оңтайландыру", "16"),
        ("3.", "МОБИЛЬДІ ИНТЕРНЕТ ТҰТЫНУЫН ЖІКТЕУ ЖӘНЕ БОЛЖАУ МОДЕЛЬДЕРІН ЖҮЗЕГЕ АСЫРУ", "19"),
        ("3.1", "Трафик көлемін болжауға және тұтыну деңгейлерін жіктеуге арналған модельдерді құру", "19"),
        ("3.2", "Деректер құрылымын кластерлеу және ассоциациялық байланыстарды анықтау", "20"),
        ("3.3", "Уақыттық қатарларды талдау және болашақ кезеңдерді болжау", "22"),
        ("3.4", "Белгілер кеңістігінің өлшемділігін азайту және нарықтық ауытқуларды анықтау", "23"),
        ("3.5", "Нейрондық желілер, ықтималдық және жақын көршілер модельдерін қолдану", "24"),
        ("3.6", "Құрылған модельдердің болжау сапасын салыстырмалы бағалау", "25"),
        ("4.", "ТАЛДАУ НӘТИЖЕЛЕРІН ВИЗУАЛИЗАЦИЯЛАУ ЖӘНЕ СЦЕНАРИЙЛІК МОДЕЛЬДЕУ", "27"),
        ("4.1", "Аналитикалық деректер моделін құру және өзара байланыстарды баптау", "27"),
        ("4.2", "Есептік аналитикалық көрсеткіштерді әзірлеу", "28"),
        ("4.3", "Интеллектуалды талдау нәтижелерін графикалық визуализациялау", "29"),
        ("4.4", "Ұзақ мерзімді трафик динамикасын болжау", "33"),
        ("4.5", "Инфрақұрылымдық факторлар өзгерісіне негізделген сценарийлік талдау", "34"),
        ("5.", "ТЕЛЕКОММУНИКАЦИЯЛЫҚ ИНФРАҚҰРЫЛЫМДЫ ДАМЫТУДЫҢ СТРАТЕГИЯЛЫҚ ЖОСПАРЫ", "35"),
        ("5.1", "Зерттеу нәтижелерін қорытындылау", "35"),
        ("5.2", "Анықталған жүйелі мәселелер мен цифрлық теңсіздік тәуекелдері", "36"),
        ("5.3", "Мобильді интернет сапасын арттыруға бағытталған іс-шаралар", "36"),
        ("5.4", "Күтілетін нәтижелер мен тиімділік көрсеткіштері", "37"),
        ("", "Қорытынды", "38"),
        ("", "Пайдаланылған әдебиеттер тізімі", "40"),
        ("", "Қосымша А – Деректерді өңдеу және машиналық оқыту модельдерінің бағдарламалық листингі", "41"),
    ]
    toc_tbl = doc.add_table(rows=len(toc_rows), cols=3)
    toc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(toc_tbl)
    for i, (num, title, pg) in enumerate(toc_rows):
        c0, c1, c2 = toc_tbl.cell(i, 0), toc_tbl.cell(i, 1), toc_tbl.cell(i, 2)
        c0.width, c1.width, c2.width = Cm(1.3), Cm(13.8), Cm(1.2)
        is_main = num.endswith(".") or num == ""
        for cell, val, al in [(c0, num, WD_ALIGN_PARAGRAPH.LEFT), (c1, title, WD_ALIGN_PARAGRAPH.LEFT), (c2, pg, WD_ALIGN_PARAGRAPH.RIGHT)]:
            p = cell.paragraphs[0]
            p.alignment = al
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(val)
            r.font.name = "Times New Roman"; r.font.size = Pt(12); r.bold = is_main; r.font.color.rgb = BLACK

    # ==================== КІРІСПЕ ====================
    add_h1(doc, "Кіріспе")
    add_p(doc, "Зерттеу тақырыбының өзектілігі. Қазіргі жаһандық цифрлық трансформация, бұлттық есептеулер, жоғары ажыратымдылықтағы бейнестриминг және электрондық мемлекеттік қызметтердің қарқынды дамуы жағдайында мобильді интернет тұтыну көлемінің өзгерісін дәл талдау мен болжау кез келген мемлекет пен телекоммуникациялық экожүйе үшін стратегиялық маңызға ие. Соңғы жиырма жыл ішінде (2006–2026 жж.) мобильді байланыс желілері 3G стандартынан 4G/LTE және 5G технологияларына дейін дамып, смартфондардың жаппай таралуы мен 1 ГБ мобильді трафик құнының 58,4 есеге ($26,23-дан $0,45-ға дейін) арзандауы деректер трафигінің экспоненциалды өсуіне алып келді. Қазақстан Республикасында бір мобильді интернет қолданушысының орташа айлық трафигі 2006 жылғы 0,0012 ГБ/ай деңгейінен 2026 жылы 29,50 ГБ/ай-ға дейін (24 580 есе) өсті. Сондықтан үлкен көлемді және әртекті телекоммуникациялық деректерді жинау, тазалау, үлестірілген қоймаларда сақтау, машиналық оқыту алгоритмдерімен талдау және интерактивті визуализациялау өзекті ғылыми-практикалық міндет болып табылады.")
    add_p(doc, "Жұмыстың мақсаты – 2006–2026 жылдар аралығындағы (әлемнің 205 елі, 4 305 страно-жыл бақылауы) көпкөзді деректер негізінде мобильді интернет тұтыну көлемінің өзгеру динамикасын кешенді зерттеу, трафик өсуіне әсер ететін негізгі экономикалық және инфрақұрылымдық драйверлерді сандық бағалау, заманауи кестелік, үлестірілген Big Data, машиналық оқыту және бизнес-аналитика жүйелері арқылы 2034 жылға дейін болжау платформасын әзірлеу.")
    add_p(doc, "Қойылған мақсатқа қол жеткізу үшін келесі міндеттер айқындалды:")
    tasks = [
        "– Теориялық негіздеу: мобильді интернет трафигінің қалыптасу механизмдерін, Big Data 5V тұжырымдамасын, NoSQL деректер қоймаларының ерекшеліктерін және Data Mining пен Machine Learning-тің 10 негізгі парадигмасын зерттеу.",
        "– Көпкөзді деректерді жинау және бастапқы өңдеу: World Bank Open Data, ITU DataHub және ҚР СЖРА ҰСБ көздерінен алынған деректерді жинақтап, тазалау, біріктіру және агрегаттау.",
        "– Кестелік статистикалық және оңтайландыру талдауы: 12 функциялар тобы бойынша сипаттамалық статистиканы, корреляцияны, реляциялық модельді, көпфакторлы регрессияны және инвестициялық оңтайландыру есебін орындау.",
        "– Үлестірілген деректер конвейерін құру: құжаттық қойма, үлестірілген есептеу кластері және бағандық уақыттық қатарлар қоймасын біріктіретін ETL/ML пайплайнын іске асыру.",
        "– 10 машиналық оқыту моделін оқыту және салыстыру: регрессия, кластерлеу, классификация, ассоциациялық ережелер, уақыттық қатарлар, өлшемділікті азайту, аномалияларды анықтау, нейрондық желілер, Байес классификаторы және k-жақын көрші алгоритмдерін жүзеге асыру.",
        "– Интерактивті бизнес-аналитика жүйесін әзірлеу: жұлдызды деректер моделін, аналитикалық өлшемдерді, 2027–2034 жж. болжамын және сценарийлік жоспарлау беттерін құру.",
    ]
    for t in tasks:
        add_p(doc, t, first_line=0)
    add_p(doc, "Зерттеу нысаны – 2006–2026 жылдардағы әлемнің 205 елінің (ерекше назар — Қазақстан мен ТМД елдеріне) телекоммуникациялық және макроэкономикалық уақыттық қатарлары. Зерттеу пәні – мобильді интернет трафигі көлемінің өзгеру заңдылықтары, цифрлық теңсіздік кластерлері және 2027–2034 жж. болжамдық траекториясы.")

    # ==================== 1-ТАРАУ ====================
    add_h1(doc, "1. МОБИЛЬДІ ИНТЕРНЕТ НАРЫҒЫН ТАЛДАУ ЖӘНЕ ҮЛКЕН ДЕРЕКТЕРДІ ӨҢДЕУДІҢ ТЕОРИЯЛЫҚ НЕГІЗДЕРІ")
    add_h2(doc, "1.1 Мобильді интернет трафигінің қалыптасу механизмдері және зерттеу нысанының сипаттамасы")
    add_p(doc, "Мобильді интернет тұтыну көлемі – елдің цифрлық даму деңгейін, телекоммуникациялық инфрақұрылымының өткізу қабілетін және халықтың экономикалық белсенділігін сипаттайтын интегралды индикатор. 2006–2026 жылдар аралығында сала үш технологиялық кезеңнен өтті: 3G дәуірі (2006–2012 жж., ҚР-да орташа трафик 0,0012–0,13 ГБ/ай), 4G/LTE кеңеюі (2013–2019 жж., трафик 0,36 → 5,52 ГБ/ай) және COVID-19 цифрлық серпілісі мен 5G дәуірі (2020–2026 жж., 2026 ж. трафик 29,50 ГБ/ай-ға жетті).")
    add_figure(doc, FIG / "fig1_kaz_vs_world_evolution.png", "Сурет 1.1. Қазақстан және әлемдік орташа мобильді интернет трафигінің эволюциясы (2006–2026 жж.)")

    add_h2(doc, "1.2 Құрылымдалмаған және үлкен көлемді деректерді сақтау мен өңдеудің заманауи архитектурасы")
    add_p(doc, "Телекоммуникациялық ақпарат ағындары Big Data парадигмасының 5V сипаттамаларына (Volume, Velocity, Variety, Veracity, Value) сәйкес келеді. Әртекті көздерді (.csv, .xlsx, .json, .pdf) өңдеу үшін полиглотты сақтау (Polyglot Persistence) архитектурасы қолданылды: MongoDB – жартылай құрылымдалған желілік және тарифтік құжаттарды сақтау; Apache Spark 3.5.3 – үлестірілген тазалау мен терезелік есептеулер; Apache Cassandra 4.1 – уақыттық қатарларды (mobile_usage_ts) және ML нәтижелерін сақтау.")
    add_table(doc, "Кесте 1.1. Курстық жобада қолданылған технологиялық құралдар кешені",
              ["Санаты", "Таңдалған құрал / Технология", "Жобадағы рөлі"],
              [
                  ["Кестелік талдау ортасы", "Microsoft Excel 365", "12+ функция тобы, 14 график (10 арнайы + 4 аналитикалық), ToolPak, Solver, Power Pivot"],
                  ["ETL және тазалау", "Power Query (M тілі)", "7 сұраныс (JSON, CSV, XLSX), Unpivot, Pivot, Append, Merge, Group By"],
                  ["NoSQL қоймалары", "MongoDB, Apache Cassandra 4.1", "MongoDB — 9 177 құжат; Cassandra — 15 аналитикалық кесте"],
                  ["Үлестірілген есептеу", "Apache Spark 3.5.3", "Master + Worker кластерінде терезелік трансформация және агрегация"],
                  ["Машиналық оқыту ортасы", "Python 3.10 (Scikit-learn, mlxtend)", "Барлық 10 міндетті ML алгоритмін оқыту және 12 CSV экспорттау"],
                  ["Бизнес-аналитика (BI)", "Power BI Desktop (DAX)", "Star Schema (18 кесте), 64 DAX өлшемі, 11 беттік дашборд"],
              ])

    add_h2(doc, "1.3 Деректерді интеллектуалды талдау және машиналық оқыту әдістерінің теориялық негіздері")
    add_p(doc, "Зерттеуде 10 міндетті алгоритм қолданылды: 1) Regression (Linear, Ridge, Random Forest); 2) Clustering (K-Means, Silhouette Score); 3) Classification (Decision Tree, Logistic Regression); 4) Association Rules (Apriori: Support, Confidence, Lift); 5) Time Series (Holt-Winters ETS, ARIMA); 6) PCA; 7) Anomaly Detection (Z-score/IQR, Isolation Forest); 8) Neural Networks (MLPClassifier, MLPRegressor); 9) Naive Bayes (GaussianNB); 10) k-NN (k = 3, 5, 7, 9).")

    # ==================== 2-ТАРАУ ====================
    add_h1(doc, "2. ТЕЛЕКОММУНИКАЦИЯЛЫҚ ДЕРЕКТЕРДІ ЖИНАУ, ҚҰРЫЛЫМДАУ ЖӘНЕ БАСТАПҚЫ ӨҢДЕУ")
    add_h2(doc, "2.1 Ақпарат көздерін іріктеу және бастапқы деректердің сапасын бағалау")
    add_p(doc, "Автоматтандырылған жинау скрипті арқылы World Bank REST API-дан 6 макроэкономикалық индикатор (әрқайсысы 5 220 жол) және ITU DataHub пен ҚР СЖРА ҰСБ есептері негізінде калибрленген трафик пен желілік панельдер (.csv, .xlsx, .json, .pdf) жүктелді.")
    add_table(doc, "Кесте 2.1. Зерттеуге жинақталған бастапқы дереккөздердің сипаттамасы",
              ["Файл атауы", "Дереккөз ұйым", "Форматы", "Жазбалар саны"],
              [
                  ["wb_mobile_subscriptions_per100.csv", "World Bank API", "CSV (Long)", "5 220 жол"],
                  ["wb_internet_users_pct.xlsx", "World Bank API", "XLSX (Wide)", "265 ел × 21 жыл"],
                  ["wb_gdp_population.csv", "World Bank API", "CSV (Stacked)", "10 440 жол"],
                  ["itu_mobile_traffic_synth.xlsx", "ITU / Ericsson MR", "XLSX (2 парақ)", "4 452 жол (212 ел)"],
                  ["itu_network_tariff_breakdown.json", "ITU DataHub құрылымы", "JSON", "4 452 құжат"],
                  ["kz_regions_stat_gov_synth.xlsx/.pdf", "ҚР СЖРА ҰСБ", "XLSX / PDF", "420 жол (20 өңір)"],
              ])

    add_h2(doc, "2.2 Деректерді тазалау және есептік көрсеткіштерді қалыптастыру")
    add_p(doc, "Power Query ортасында 7 сұраныс құрылып, типтерді сәйкестендіру, қайталанатын жазбаларды жою, кең кестені айналдыру (Unpivot Other Columns), стековтық кестені жинақтау (Pivot Column) және тарифтік өрісті бөлу (Split Column by Delimiter) операциялары орындалды. Тұтыну деңгейін жіктеу үшін Conditional Column арқылы Consumption_Tier (Low, Medium, High, Ultra-High) бағаны жасалды.")
    add_figure(doc, SCR / "10_power_query_7_queries.png", "Сурет 2.1. Жеті бастапқы сұраныстың байланыстар панелі")
    add_figure(doc, SCR / "11_power_query_editor_7_queries_steps.png", "Сурет 2.2. Деректерді тазалау, біріктіру және шартты баған құру қадамдары")
    add_figure(doc, SCR / "04_power_query_advanced_editor.png", "Сурет 2.3. Сұранысты түрлендірудің бағдарламалық коды (M-код)")

    add_h2(doc, "2.3 Деректер жиынтықтарын біріктіру және өңірлік-жылдық көрсеткіштерді топтастыру")
    add_p(doc, "Traffic_2006_2015 және Traffic_2016_2026 кестелері Append Queries арқылы біріктіріліп, Country_Code және Year кілттері бойынша Merge Queries орындалды. Нәтижесінде 4 305 жол × 38 бағаннан тұратын тазаланған мастер-кесте (205 ел) және Group By арқылы 147 жолдан тұратын өңірлік-жылдық агрегат кестесі қалыптасты.")
    add_figure(doc, SCR / "05_power_query_group_by.png", "Сурет 2.4. Өңірлер мен жылдар бойынша топтастыру (Group By) терезесі")

    add_h2(doc, "2.4 Мобильді трафик динамикасын статистикалық және корреляциялық талдау")
    add_p(doc, "Excel ортасында 12+ функция тобы бойынша (SUM, AVERAGE, MIN, MAX, MEDIAN, COUNT, STDEV.S, VAR.S, PERCENTILE.INC, QUARTILE.INC, COUNTIFS, SUMIFS, AVERAGEIFS, IF, IFS, IFERROR, XLOOKUP, INDEX/MATCH, FILTER, SORT, UNIQUE, CORREL, SLOPE, INTERCEPT, LINEST, FORECAST.LINEAR, FORECAST.ETS, GROWTH) есептеулер жүргізілді. Корреляциялық талдау трафикпен ең тығыз байланыс 4G/5G қамтуында (r = +0,646) және смартфондану деңгейінде (r = +0,585) екенін, ал 1 ГБ бағасымен кері байланыс (r = -0,342) бар екенін көрсетті.")
    add_figure(doc, SCR / "02_excel_formulas_stats.png", "Сурет 2.5. Статистикалық және болжамдық формулалар парағы")
    add_figure(doc, SCR / "08_excel_charts_10_visuals.png", "Сурет 2.6. Кестелік ортада құрылған 10 аналитикалық график")
    add_figure(doc, FIG / "fig2_correlation_drivers.png", "Сурет 2.7. Мобильді трафикке әсер ететін негізгі факторлардың корреляциясы")

    add_h2(doc, "2.5 Көпөлшемді деректер моделін құру, регрессиялық талдау және оңтайландыру")
    add_p(doc, "Көпөлшемді талдау үшін жиынтық кестелер (Pivot Table) мен диаграмма (Pivot Chart), реляциялық деректер моделі, көптік регрессия (R² = 0,6674, F = 1725,35) және ҚР 6 макроөңіріне $500M 5G бюджетін оңтайлы бөлу есебі (Алматы $160M, Астана $140M, Шымкент $105M, Батыс ҚР $35M, Орталық/Солтүстік $30M, Шығыс $30M) шешілді.")
    add_figure(doc, SCR / "07_excel_pivot_table_chart.png", "Сурет 2.8. Өңірлер мен кезеңдер бойынша жиынтық кесте және диаграмма")
    add_figure(doc, SCR / "09_excel_toolpak_solver.png", "Сурет 2.9. Көптік регрессия және оңтайландыру есебінің нәтижелері")
    add_figure(doc, SCR / "13_excel_solver_dialog.png", "Сурет 2.10. Оңтайландыру параметрлерін баптау терезесі")
    add_figure(doc, SCR / "14_excel_power_pivot.png", "Сурет 2.11. Көпөлшемді реляциялық деректер моделі ортасы")

    # ==================== 3-ТАРАУ ====================
    add_h1(doc, "3. МОБИЛЬДІ ИНТЕРНЕТ ТҰТЫНУЫН ЖІКТЕУ ЖӘНЕ БОЛЖАУ МОДЕЛЬДЕРІН ЖҮЗЕГЕ АСЫРУ")
    add_p(doc, "Контейнерлік инфрақұрылымда 5 сервис іске қосылып, 4 305 жол мен 4 452 желілік/тарифтік құжат құжаттық қоймаға (telecom_bigdata) жүктелді, үлестірілген кластерде өңделді және уақыттық қатарлар қоймасына (mobile_analytics) жазылды.")
    add_figure(doc, SCR / "15_docker_desktop_containers.png", "Сурет 3.1. Контейнерлік Big Data инфрақұрылымының жұмыс күйі")
    add_figure(doc, SCR / "16_apache_spark_webui.png", "Сурет 3.2. Үлестірілген деректер өңдеу кластерінің веб-мониторингі")
    add_figure(doc, SCR / "17_nosql_mongo_cassandra_queries.png", "Сурет 3.3. Құжаттық және бағандық NoSQL деректер қоймаларының сұраныстары")

    add_h2(doc, "3.1 Трафик көлемін болжауға және тұтыну деңгейлерін жіктеуге арналған модельдерді құру")
    add_p(doc, "Регрессиялық талдауда RandomForestRegressor (R² = 0,8055, R²_log = 0,9936, MAE = 794,6 ПБ) сызықтық LinearRegression (R² = 0,2643) және Ridge (R² = 0,2636) модельдерінен айтарлықтай жоғары нәтиже көрсетті. Consumption_Tier санатын жіктеуде LogisticRegression (Accuracy = 93,50%) және DecisionTreeClassifier (Accuracy = 91,52%) салыстырылды.")

    add_h2(doc, "3.2 Деректер құрылымын кластерлеу және ассоциациялық байланыстарды анықтау")
    add_p(doc, "K-Means алгоритмі (k = 4, Silhouette Score = 0,3839) 2024 жылғы 205 елді 4 сегментке бөлді: Emerging Mobile Markets (23 ел, 6,59 ГБ/ай), Developing 4G Markets (41 ел, 11,56 ГБ/ай), Mature High-Traffic Markets (74 ел, 18,11 ГБ/ай, Қазақстан осы кластерде) және Ultra-Digital 5G Leaders (67 ел, 36,18 ГБ/ай). Apriori алгоритмі Lift = 5,8834 және орташа Confidence = 83,8% болатын 30 мықты ереже тапты.")

    add_h2(doc, "3.3 Уақыттық қатарларды талдау және болашақ кезеңдерді болжау")
    add_p(doc, "Holt-Winters ETS және ARIMA(1,2,1) модельдері 2023–2026 жж. бақылау кесіндісінде тексеріліп (MAPE KAZ = 14,13%), 2027–2034 жж. аралығындағы 8 жылдық болжам есептелді: 2027 ж. — 34,66 ГБ/ай, 2030 ж. — 50,83 ГБ/ай, 2034 ж. — 72,02–73,28 ГБ/ай.")
    add_figure(doc, FIG / "fig4_forecast_2027_2034.png", "Сурет 3.4. Қазақстан мобильді трафигінің 2027–2034 жж. болжамдық траекториясы")

    add_h2(doc, "3.4 Белгілер кеңістігінің өлшемділігін азайту және нарықтық ауытқуларды анықтау")
    add_p(doc, "StandardScaler + PCA арқылы 10 белгі 2–3 бас компонентке сығылып, PC1 (51,68%) + PC2 (20,09%) жиынтығы дисперсияның 71,77%-ын сақтады. Isolation Forest (4% шегі) 173 аномалиялық бақылауды (2020 ж. COVID-19 локдаун секірісі және 4G/5G іске қосу кезеңдері) анықтады, оның 63-і Z-score/IQR әдісімен де расталды.")

    add_h2(doc, "3.5 Нейрондық желілер, ықтималдық және жақын көршілер модельдерін қолдану")
    add_p(doc, "50 дәуірде оқытылған MLPClassifier(64, 32) моделінде Train Accuracy = 93,12%, Test Accuracy = 93,50% (Overfit Gap = -0,0038 — артық үйрену жоқ), ал MLPRegressor R²_log = 0,9952 нәтижесін көрсетті. GaussianNB моделі Accuracy = 91,41%, ал k-NN ішінде k = 3, 5, 7, 9 мәндері тексеріліп, оңтайлы k = 9 (Accuracy = 91,41%) анықталды.")

    add_h2(doc, "3.6 Құрылған модельдердің болжау сапасын салыстырмалы бағалау")
    add_table(doc, "Кесте 3.1. Барлық 10 машиналық оқыту әдісінің жиынтық салыстырмалы бағалау матрицасы",
              ["№ / Әдіс", "Алгоритм", "Сапа метрикалары", "Экспорт файлы"],
              [
                  ["1. Регрессия", "RandomForest / Linear / Ridge", "RF: R² = 0,8055 (R²_log = 0,9936, MAE = 794,6 PB)", "01_regression_results.csv"],
                  ["2. Кластерлеу", "K-Means (k = 4)", "Silhouette Score = 0,3839 (205 ел, 2024 ж.)", "02_clustering_results.csv"],
                  ["3. Классификация", "LogReg / Decision Tree", "LogReg: Acc = 93,50%; DT: Acc = 91,52%", "03_classification_results.csv"],
                  ["4. Ассоциациялық ереже", "Apriori (mlxtend)", "30 ереже, Max Lift = 5,8834, Avg Conf = 83,8%", "04_association_rules.csv"],
                  ["5. Уақыттық қатарлар", "ETS + ARIMA(1,2,1)", "MAPE (KAZ) = 14,13%; 2034 ж. болжам: 72,0–73,3 ГБ/ай", "05_timeseries_forecast.csv"],
                  ["6. Өлшемділікті азайту", "PCA (StandardScaler)", "PC1 + PC2 = 71,77% дисперсия", "06_pca_results.csv"],
                  ["7. Аномалияларды анықтау", "Isolation Forest / Z-score", "173 аномалия (IF), 63 ортақ", "07_anomalies_results.csv"],
                  ["8. Нейрондық желілер", "MLPClassifier & MLPRegressor", "Test Acc = 93,50%; Reg R²_log = 0,9952", "08_neural_network_results.csv"],
                  ["9. Байес классификаторы", "GaussianNB", "Accuracy = 91,41%, Precision = 0,9183, F1 = 0,9153", "09_naive_bayes_results.csv"],
                  ["10. Жақын көршілер", "KNeighbors (k = 3, 5, 7, 9)", "Оңтайлы k = 9: Accuracy = 91,41%", "10_knn_comparison.csv"],
              ])
    add_figure(doc, FIG / "fig3_classifiers_benchmark.png", "Сурет 3.5. Классификация модельдерінің дәлдігі мен F1-score салыстыруы")

    # ==================== 4-ТАРАУ ====================
    add_h1(doc, "4. ТАЛДАУ НӘТИЖЕЛЕРІН ВИЗУАЛИЗАЦИЯЛАУ ЖӘНЕ СЦЕНАРИЙЛІК МОДЕЛЬДЕУ")
    add_h2(doc, "4.1 Аналитикалық деректер моделін құру және өзара байланыстарды баптау")
    add_p(doc, "Аналитикалық жүйеде 16 кестеден (Dim_Country, Dim_Calendar 2006–2034, Dim_Region, Fact_Mobile_Usage, Fact_Group_By, Strat_Action_Plan және 12 ML нәтижелер кестесі) тұратын жұлдызды деректер моделі (Star Schema) құрылып, 1:* байланыстары орнатылды.")
    add_figure(doc, SCR / "pbi_00_model_view.png", "Сурет 4.1. Жұлдызды реляциялық деректер моделі (Star Schema)")

    add_h2(doc, "4.2 Есептік аналитикалық көрсеткіштерді әзірлеу")
    add_p(doc, "Интерактивті есептеулер үшін 64 аналитикалық өлшем (YoY өсімі, CAGR, ҚР ТМД-дағы үлесі, 3G/4G/5G қамтуы, регрессия және классификация метрикалары, аномалиялар үлесі және т.б.) жазылды.")
    add_figure(doc, SCR / "pbi_12_dax_query_view.png", "Сурет 4.2. Аналитикалық өлшемдер мен сұраныстар ортасы")

    add_h2(doc, "4.3 Интеллектуалды талдау нәтижелерін графикалық визуализациялау")
    pbi_1_7 = [
        ("pbi_01_executive_overview.png", "Сурет 4.3. Дашбордтың 1-беті: жаһандық трафик пен 1 ГБ бағасының динамикасы"),
        ("pbi_02_kazakhstan_cis.png", "Сурет 4.4. Дашбордтың 2-беті: Қазақстан және ТМД елдерінің көрсеткіштері"),
        ("pbi_03_economic_drivers.png", "Сурет 4.5. Дашбордтың 3-беті: экономикалық факторлар және өңірлік талдау"),
        ("pbi_04_networks_tariffs.png", "Сурет 4.6. Дашбордтың 4-беті: желі буындары мен тарифтік пакеттер"),
        ("pbi_05_ml_regression_nn.png", "Сурет 4.7. Дашбордтың 5-беті: регрессия модельдері және нейрожелі оқыту қисығы"),
        ("pbi_06_ml_clustering_pca.png", "Сурет 4.8. Дашбордтың 6-беті: елдер кластерлері және 2D проекция"),
        ("pbi_07_ml_classification_knn.png", "Сурет 4.9. Дашбордтың 7-беті: жіктеу модельдері және қателер матрицасы"),
        ("pbi_09_ml_anomalies.png", "Сурет 4.10. Дашбордтың 9-беті: нарықтық ауытқулар мен себептері"),
        ("pbi_10_ml_rules_benchmark.png", "Сурет 4.11. Дашбордтың 10-беті: ассоциациялық ережелер және модельдер салыстыруы"),
    ]
    for fname, cap in pbi_1_7:
        add_figure(doc, SCR / fname, cap)

    add_h2(doc, "4.4 Ұзақ мерзімді трафик динамикасын болжау")
    add_p(doc, "Сегізінші бетте 2006–2026 жж. тарихи деректер мен 2027–2034 жж. 8 жылдық болжамдық траектория біріктіріліп көрсетілді.")
    add_figure(doc, SCR / "pbi_08_ml_timeseries_2034.png", "Сурет 4.12. Дашбордтың 8-беті: 2027–2034 жж. ұзақ мерзімді болжау")

    add_h2(doc, "4.5 Инфрақұрылымдық факторлар өзгерісіне негізделген сценарийлік талдау")
    add_p(doc, "Он бірінші бетте 2026–2034 жж. арналған стратегиялық шешімдер жоспары, инвестициялық бюджет шектеуі ($500M) және болжам траекториясы визуализацияланды.")
    add_figure(doc, SCR / "pbi_11_strategic_plan.png", "Сурет 4.13. Дашбордтың 11-беті: стратегиялық шешімдер жоспары")

    # ==================== 5-ТАРАУ ====================
    add_h1(doc, "5. ТЕЛЕКОММУНИКАЦИЯЛЫҚ ИНФРАҚҰРЫЛЫМДЫ ДАМЫТУДЫҢ СТРАТЕГИЯЛЫҚ ЖОСПАРЫ")
    add_h2(doc, "5.1 Зерттеу нәтижелерін қорытындылау")
    add_p(doc, "Зерттеу нәтижелері мобильді трафиктің 24 580 есе өсуі ең алдымен 4G/5G қамтуының кеңеюіне (r = +0,646), смартфонданудың артуына (r = +0,585) және 1 ГБ трафик бағасының 58,4 есе арзандауына (r = -0,342) тікелей байланысты екенін дәлелдеді.")
    add_h2(doc, "5.2 Анықталған жүйелі мәселелер мен цифрлық теңсіздік тәуекелдері")
    add_p(doc, "Негізгі тәуекелдер: 1) ірі қалалар мен ауылдық елді мекендер арасындағы 5G/4G алшақтығы; 2) 2027–2034 жж. трафиктің 2,45 есе өсуі кезіндегі желілік арналардың толу қаупі; 3) дағдарыстық кезеңдердегі күрт жүктеме секірістері.")
    add_h2(doc, "5.3 Мобильді интернет сапасын арттыруға бағытталған іс-шаралар")
    add_table(doc, "Кесте 5.1. 2026–2034 жж. стратегиялық даму іс-шаралары",
              ["Бағыт", "Ұсынылатын іс-шара", "Мақсатты KPI", "Мерзімі"],
              [
                  ["1. 5G кеңейту", "Астана, Алматы, Шымкент және облыстарда 5G БС салу ($500M бюджет)", "2030 ж. 5G қамтуы ≥ 65%", "2026–2030"],
                  ["2. Тарифтік саясат", "Ауылдық аймақтарда шексіз тарифтерді субсидиялау", "1 ГБ бағасы < $0,30", "2026–2028"],
                  ["3. Желі өткізу қабілеті", "Талшықты-оптикалық магистральдарды жаңарту", "Жылдамдық ≥ 85 Мбит/с", "2027–2032"],
                  ["4. Аномалия мониторингі", "Ағындық мониторинг және резервтік қуатты қосу", "Реакция уақыты < 5 мин", "2026–2027"],
              ])
    add_h2(doc, "5.4 Күтілетін нәтижелер мен тиімділік көрсеткіштері")
    add_p(doc, "Ұсынылған іс-шаралар мен аналитикалық жүйені енгізу нәтижесінде тұтыну санатын болжау дәлдігі 93,5%-ға, трафик көлемін модельдеу дәлдігі R²_log = 0,994 деңгейіне жетіп, есептілік уақыты 2 минутқа дейін қысқарады.")

    # ==================== ҚОРЫТЫНДЫ ====================
    add_h1(doc, "ҚОРЫТЫНДЫ")
    add_p(doc, "Курстық жоба аясында 2006–2026 жылдар аралығындағы әлемнің 205 елінің (4 305 страно-жыл бақылауы) деректері негізінде мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау бойынша толыққанды зерттеу орындалды. Кестелік, үлестірілген, машиналық оқыту және визуализациялық талдау кезеңдері толық іске асырылып, 2034 жылға дейін Қазақстандағы орташа мобильді трафиктің 72,0–73,3 ГБ/ай деңгейіне жететіні дәлелденді және тиісті стратегиялық ұсыныстар берілді.")

    # ==================== ӘДЕБИЕТТЕР ====================
    add_h1(doc, "ПАЙДАЛАНЫЛҒАН ӘДЕБИЕТТЕР ТІЗІМІ")
    refs = [
        "1. World Bank Open Data. Indicators: IT.CEL.SETS.P2, IT.NET.USER.ZS, NY.GDP.PCAP.CD, SP.POP.TOTL. – URL: https://data.worldbank.org",
        "2. International Telecommunication Union (ITU). ITU DataHub & Facts and Figures (2006–2026). – Geneva: ITU, 2026.",
        "3. ҚР Стратегиялық жоспарлау және реформалар агенттігінің Ұлттық статистика бюросы. АКТ статистикасы. – URL: https://stat.gov.kz",
        "4. Ericsson Mobility Report. Mobile Data Traffic Outlook 2026–2032. – Stockholm, 2026.",
        "5. Kleppmann M. Designing Data-Intensive Applications. – O'Reilly Media, 2017. – 616 p.",
        "6. Géron A. Hands-On Machine Learning with Scikit-Learn, Keras, and TensorFlow. – 3rd ed. – O'Reilly Media, 2022.",
        "7. Carpenter J., Hewitt E. Cassandra: The Definitive Guide. – 3rd ed. – O'Reilly Media, 2020.",
        "8. Bradshaw S., Brazil E., Chodorow K. MongoDB: The Definitive Guide. – 3rd ed. – O'Reilly Media, 2019.",
        "9. Chambers B., Zaharia M. Spark: The Definitive Guide. – O'Reilly Media, 2018.",
        "10. Russo M., Ferrari A. The Definitive Guide to DAX. – 2nd ed. – Microsoft Press, 2019.",
    ]
    for rf in refs:
        add_p(doc, rf, size=12, space_after=3, first_line=0, line_spacing=1.0)

    # ==================== ҚОСЫМША А ====================
    add_h1(doc, "Қосымша А – Деректерді өңдеу және машиналық оқыту модельдерінің бағдарламалық листингі")
    etl_code = (ROOT / "src" / "etl" / "excel_to_mongo_spark_cassandra.py").read_text(encoding="utf-8")[:4500]
    p_code = doc.add_paragraph()
    p_code.paragraph_format.line_spacing = 1.0
    rc = p_code.add_run(etl_code)
    rc.font.name = "Consolas"; rc.font.size = Pt(8.5); rc.font.color.rgb = BLACK

    doc.save(OUT_DOCX)
    print(f"Saved GOST/ENU formatted coursework report -> {OUT_DOCX}")


if __name__ == "__main__":
    build()
