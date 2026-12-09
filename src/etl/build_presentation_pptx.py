# -*- coding: utf-8 -*-
"""
Генератор 14-слайдовой защитной презентации (PPTX, 16:9, на казахском языке)
по теме: «Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау» (2006–2026)
Палитра: Telecom 5G (#0B1F3A Deep Navy, #00A8E8 5G Cyan, #10B981 Emerald, #F59E0B Amber).
"""
from pathlib import Path
from PIL import Image as PILImage
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[2]
SCR = ROOT / "screenshots"
FIG = ROOT / "docs" / "figures"
OUT_PPTX = ROOT / "docs" / "Mobile_Internet_Qorgau_Prezentaciya.pptx"

NAVY = RGBColor(0x0B, 0x1F, 0x3A)
CYAN = RGBColor(0x00, 0xA8, 0xE8)
EMERALD = RGBColor(0x10, 0xB9, 0x81)
AMBER = RGBColor(0xF5, 0x9E, 0x0B)
DARK_TXT = RGBColor(0x1E, 0x29, 0x3B)
MUTED = RGBColor(0x64, 0x74, 0x8B)
LIGHT_BG = RGBColor(0xF4, 0xF7, 0xFB)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CARD_BORDER = RGBColor(0xCB, 0xD5, 0xE1)

FONT = "Segoe UI"


def set_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header(slide, sec_num, title, subtitle, page_no):
    # Top accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
    bar.fill.solid(); bar.fill.fore_color.rgb = CYAN; bar.line.fill.background()

    # Section tag
    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.20), Inches(8.0), Inches(0.28))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run(); r.text = sec_num; r.font.name = FONT; r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = CYAN

    # Title
    tb2 = slide.shapes.add_textbox(Inches(0.55), Inches(0.45), Inches(11.5), Inches(0.45))
    p2 = tb2.text_frame.paragraphs[0]
    r2 = p2.add_run(); r2.text = title; r2.font.name = FONT; r2.font.size = Pt(22); r2.font.bold = True; r2.font.color.rgb = NAVY

    # Footer
    ft = slide.shapes.add_textbox(Inches(0.55), Inches(7.12), Inches(10.0), Inches(0.25))
    pf = ft.text_frame.paragraphs[0]
    rf = pf.add_run(); rf.text = f"Л.Н. Гумилев атындағы ЕҰУ  •  {subtitle}"; rf.font.name = FONT; rf.font.size = Pt(9.5); rf.font.color.rgb = MUTED

    pg = slide.shapes.add_textbox(Inches(11.8), Inches(7.12), Inches(1.0), Inches(0.25))
    pp = pg.text_frame.paragraphs[0]; pp.alignment = PP_ALIGN.RIGHT
    rp = pp.add_run(); rp.text = f"{page_no:02d} / 14"; rp.font.name = FONT; rp.font.size = Pt(10); rp.font.bold = True; rp.font.color.rgb = NAVY


def add_card(slide, x, y, w, h, title=None, body=None, accent=CYAN, bg=WHITE, title_size=12, body_size=10.5):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = bg
    sh.line.color.rgb = CARD_BORDER; sh.line.width = Pt(1)
    sh.adjustments[0] = 0.04

    if accent:
        stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.08), Inches(0.06), Inches(h - 0.16))
        stripe.fill.solid(); stripe.fill.fore_color.rgb = accent; stripe.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(x + 0.16), Inches(y + 0.10), Inches(w - 0.26), Inches(h - 0.18))
    tf = tb.text_frame; tf.word_wrap = True
    if title:
        p = tf.paragraphs[0]
        r = p.add_run(); r.text = title; r.font.name = FONT; r.font.size = Pt(title_size); r.font.bold = True; r.font.color.rgb = NAVY
    if body:
        p = tf.add_paragraph() if title else tf.paragraphs[0]
        p.space_before = Pt(4)
        r = p.add_run(); r.text = body; r.font.name = FONT; r.font.size = Pt(body_size); r.font.color.rgb = DARK_TXT
    return sh


def add_kpi(slide, x, y, w, h, val, lbl, sub, color=CYAN):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = WHITE
    sh.line.color.rgb = CARD_BORDER; sh.line.width = Pt(1); sh.adjustments[0] = 0.06
    top = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x + 0.15), Inches(y), Inches(w - 0.30), Inches(0.06))
    top.fill.solid(); top.fill.fore_color.rgb = color; top.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(x + 0.14), Inches(y + 0.12), Inches(w - 0.28), Inches(h - 0.18))
    tf = tb.text_frame; tf.word_wrap = True
    p1 = tf.paragraphs[0]
    r1 = p1.add_run(); r1.text = val; r1.font.name = FONT; r1.font.size = Pt(24); r1.font.bold = True; r1.font.color.rgb = color
    p2 = tf.add_paragraph(); p2.space_before = Pt(3)
    r2 = p2.add_run(); r2.text = lbl; r2.font.name = FONT; r2.font.size = Pt(11); r2.font.bold = True; r2.font.color.rgb = NAVY
    p3 = tf.add_paragraph(); p3.space_before = Pt(2)
    r3 = p3.add_run(); r3.text = sub; r3.font.name = FONT; r3.font.size = Pt(9.5); r3.font.color.rgb = MUTED


def add_img_box(slide, img_path, x, y, w, h, caption=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = WHITE
    sh.line.color.rgb = CARD_BORDER; sh.line.width = Pt(1)
    pad = 0.05
    cap_h = 0.28 if caption else 0.0
    avail_w = max(0.1, w - 2 * pad)
    avail_h = max(0.1, h - 2 * pad - cap_h)
    with PILImage.open(img_path) as im:
        iw, ih = im.size
    scale = min(avail_w / iw, avail_h / ih)
    draw_w = iw * scale
    draw_h = ih * scale
    img_x = x + pad + (avail_w - draw_w) / 2.0
    img_y = y + pad + (avail_h - draw_h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(img_x), Inches(img_y), width=Inches(draw_w), height=Inches(draw_h))
    if caption:
        tb = slide.shapes.add_textbox(Inches(x + 0.08), Inches(y + h - 0.27), Inches(w - 0.16), Inches(0.24))
        p = tb.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = caption; r.font.name = FONT; r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = NAVY


def add_table(slide, x, y, w, h, headers, rows, font_size=9.5):
    tbl_shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table
    for j, htxt in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.fill.solid(); cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        r = p.add_run(); r.text = htxt; r.font.name = FONT; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = WHITE
    for i, row in enumerate(rows, 1):
        bg = WHITE if i % 2 == 1 else RGBColor(0xF1, 0xF5, 0xF9)
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.fill.solid(); cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            r = p.add_run(); r.text = str(val); r.font.name = FONT; r.font.size = Pt(font_size - 0.3); r.font.color.rgb = DARK_TXT


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    SUB = "Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау (2006–2026)"

    # ---------------- SLIDE 1: Title Slide (Dark Telecom Theme) ----------------
    s1 = prs.slides.add_slide(blank); set_bg(s1, NAVY)
    badge = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(0.65), Inches(4.5), Inches(0.45))
    badge.fill.solid(); badge.fill.fore_color.rgb = CYAN; badge.line.fill.background()
    p = badge.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = "BIG DATA & 5G  •  ТЕЛЕКОМ-АНАЛИТИКА"; r.font.name = FONT; r.font.size = Pt(12); r.font.bold = True; r.font.color.rgb = NAVY

    tbox = s1.shapes.add_textbox(Inches(0.75), Inches(1.4), Inches(11.8), Inches(1.8))
    tf = tbox.text_frame; tf.word_wrap = True
    p0 = tf.paragraphs[0]
    r0 = p0.add_run(); r0.text = "Л.Н. ГУМИЛЕВ АТЫНДАҒЫ ЕУРАЗИЯ ҰЛТТЫҚ УНИВЕРСИТЕТІ\n«Ақпараттық технологиялар» факультеті  •  «Ақпараттық жүйелер» кафедрасы"
    r0.font.name = FONT; r0.font.size = Pt(12.5); r0.font.color.rgb = CYAN
    p1 = tf.add_paragraph(); p1.space_before = Pt(16)
    r1 = p1.add_run(); r1.text = "Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау"
    r1.font.name = FONT; r1.font.size = Pt(34); r1.font.bold = True; r1.font.color.rgb = WHITE
    p2 = tf.add_paragraph(); p2.space_before = Pt(10)
    r2 = p2.add_run(); r2.text = "«6В06103 – Ақпараттық жүйелер» мамандығы бойынша курстық жоба"
    r2.font.name = FONT; r2.font.size = Pt(15); r2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    kpis1 = [
        ("2006–2026", "21 жылдық талдау", "205 ел + ҚР өңірлері", CYAN),
        ("4 305 жол", "Тазаланған панель", "World Bank, ITU, БНС РК", EMERALD),
        ("10 ML әдісі", "Болжам және кластер", "R²_log = 0,994 / Acc 93,5%", AMBER),
        ("Power BI", "11 беттік дашборд", "Star Schema + 64 DAX өлшемі", CYAN),
    ]
    for i, (v, l, sb, c) in enumerate(kpis1):
        sh = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75 + i * 3.0), Inches(4.05), Inches(2.8), Inches(1.45))
        sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor(0x13, 0x2B, 0x4D)
        sh.line.color.rgb = c; sh.line.width = Pt(1.5)
        tb = s1.shapes.add_textbox(Inches(0.9 + i * 3.0), Inches(4.18), Inches(2.5), Inches(1.2))
        tfk = tb.text_frame; tfk.word_wrap = True
        pk1 = tfk.paragraphs[0]; rk1 = pk1.add_run(); rk1.text = v; rk1.font.name = FONT; rk1.font.size = Pt(22); rk1.font.bold = True; rk1.font.color.rgb = c
        pk2 = tfk.add_paragraph(); pk2.space_before = Pt(4); rk2 = pk2.add_run(); rk2.text = l; rk2.font.name = FONT; rk2.font.size = Pt(11.5); rk2.font.bold = True; rk2.font.color.rgb = WHITE
        pk3 = tfk.add_paragraph(); pk3.space_before = Pt(2); rk3 = pk3.add_run(); rk3.text = sb; rk3.font.name = FONT; rk3.font.size = Pt(9.5); rk3.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)

    meta = s1.shapes.add_textbox(Inches(0.75), Inches(6.05), Inches(11.8), Inches(0.85))
    pm = meta.text_frame.paragraphs[0]
    rm = pm.add_run(); rm.text = "ОРЫНДАҒАН: АЖ – 41 тобының студенті  |  ҚОРҒАУ ОРНЫ МЕН ЖЫЛЫ: Астана, 2026 ж."
    rm.font.name = FONT; rm.font.size = Pt(12); rm.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    # ---------------- SLIDE 2: Кіріспе және Өзектілігі ----------------
    s2 = prs.slides.add_slide(blank); set_bg(s2, LIGHT_BG)
    add_header(s2, "01 / КІРІСПЕ ЖӘНЕ ӨЗЕКТІЛІК", "Зерттеудің өзектілігі, мақсаты және міндеттері", SUB, 2)
    add_kpi(s2, 0.55, 1.05, 3.9, 1.35, "24 580×", "2006–2026 жж. ҚР трафик өсуі", "0,0012 ГБ/ай → 29,50 ГБ/ай (1 қолданушы)", CYAN)
    add_kpi(s2, 4.70, 1.05, 3.9, 1.35, "58,4 есе", "1 ГБ мобильді трафик арзандауы", "$26,23/ГБ (2006) → $0,45/ГБ (2026)", EMERALD)
    add_kpi(s2, 8.85, 1.05, 3.9, 1.35, "8 452 ЭБ", "Жаһандық жиынтық трафик", "8,45 ЗБ • 205 ел, 4 305 бақылау", AMBER)
    add_card(s2, 0.55, 2.58, 12.2, 1.15, "ЖҰМЫСТЫҢ МАҚСАТЫ",
             "2006–2026 жж. аралығындағы 205 елдің деректері негізінде мобильді интернет тұтыну көлемінің өсу драйверлерін сандық бағалау, Excel/Power Query, Docker Big Data (MongoDB + Apache Spark + Apache Cassandra), 10 Machine Learning әдісі және Power BI арқылы 2034 жылға дейінгі болжамдық платформаны құру.",
             CYAN, WHITE, 12, 11)
    steps_road = [
        ("01", "World Bank API, ITU және БНС АСПиР РК көздерінен 4 форматта (CSV, XLSX, JSON, PDF) дерек жинау"),
        ("02", "Excel Power Query (7 сұраныс): Unpivot, Pivot, Append, Merge, Conditional Column, Group By"),
        ("03", "Excel 10+ график, 12 функция тобы (XLOOKUP, LINEST, FORECAST.ETS), ToolPak, Solver, Power Pivot"),
        ("04", "Docker Compose: MongoDB + Apache Spark 3.5 + Apache Cassandra 4.1 ETL конвейері"),
        ("05", "Python ортасында 10 Machine Learning әдісін оқыту және Cassandra-ға жазу"),
        ("06", "Power BI Desktop: 11 беттік қазақша дашборд, 64 DAX өлшемі және 2027–2034 жж. болжамы"),
    ]
    for idx, (num, txt) in enumerate(steps_road):
        col, row = idx % 3, idx // 3
        add_card(s2, 0.55 + col * 4.12, 3.92 + row * 1.50, 3.95, 1.32, f"КЕЗЕҢ {num}", txt, EMERALD if idx % 2 else NAVY, WHITE, 11, 10)

    # ---------------- SLIDE 3: Big Data Полиглотты Архитектурасы ----------------
    s3 = prs.slides.add_slide(blank); set_bg(s3, LIGHT_BG)
    add_header(s3, "02 / ДЕРЕКТЕР ИНЖЕНЕРИЯСЫ", "Docker Big Data архитектурасы: MongoDB, Spark және Cassandra", SUB, 3)
    arch_cards = [
        ("1. Дереккөздер (4 формат)", "World Bank API + ITU + БНС РК:\n• CSV, XLSX, JSON, PDF\n• 205 ел (2006–2026 жж.)\n• 4 305 × 38 баған", CYAN),
        ("2. Power Query & Excel", "7 M-тілі сұранысы:\n• Unpivot / Pivot / Append\n• Merge Queries + Fill Down\n• ToolPak + Solver + Power Pivot", EMERALD),
        ("3. Docker NoSQL + Spark", "5 контейнер (mobile-bigdata):\n• MongoDB (telecom_bigdata)\n• Apache Spark 3.5.3 (ETL)\n• Cassandra 4.1 (mobile_analytics)", AMBER),
        ("4. Machine Learning", "Python 3.10 (ml-worker):\n• Cassandra-дан оқу\n• 10 ML алгоритмді оқыту\n• 12 CSV + 12 CQL кестесі", NAVY),
        ("5. Power BI (11 бет)", "Аналитикалық экожүйе:\n• Star Schema (18 кесте)\n• 64 DAX өлшемі\n• 11 бет + Шешім жоспары", CYAN),
    ]
    for i, (t, b, c) in enumerate(arch_cards):
        add_card(s3, 0.55 + i * 2.48, 1.05, 2.34, 2.55, t, b, c, WHITE, 11, 9.5)
    add_img_box(s3, SCR / "15_docker_desktop_containers.png", 0.55, 3.78, 4.0, 3.15, "Docker Desktop: 5 белсенді контейнер")
    add_img_box(s3, SCR / "16_apache_spark_webui.png", 4.68, 3.78, 4.0, 3.15, "Apache Spark 3.5.3 Master Web UI (FINISHED)")
    add_img_box(s3, SCR / "17_nosql_mongo_cassandra_queries.png", 8.81, 3.78, 4.0, 3.15, "MongoDB (4 305 док.) + Cassandra CQL сұраныстары")

    # ---------------- SLIDE 4: Excel & Power Query ----------------
    s4 = prs.slides.add_slide(blank); set_bg(s4, LIGHT_BG)
    add_header(s4, "03 / EXCEL ЖӘНЕ POWER QUERY", "Power Query (7 сұраныс), Excel формулалары, 10 график және Pivot", SUB, 4)
    add_img_box(s4, SCR / "11_power_query_editor_7_queries_steps.png", 0.55, 1.05, 6.0, 3.55, "Power Query Editor: 7 сұраныс, Merge Queries және Conditional Column")
    add_img_box(s4, SCR / "02_excel_formulas_stats.png", 6.70, 1.05, 6.05, 3.55, "Excel_Formulas_Stats: 12+ функция тобы (XLOOKUP, LINEST, FORECAST.ETS)")
    add_img_box(s4, SCR / "07_excel_pivot_table_chart.png", 0.55, 4.75, 4.0, 2.25, "Pivot_Table_Analysis (жиынтық кесте)")
    add_img_box(s4, SCR / "08_excel_charts_10_visuals.png", 4.68, 4.75, 4.0, 2.25, "Charts_10_Visuals (10 график)")
    add_img_box(s4, SCR / "14_excel_power_pivot.png", 8.81, 4.75, 3.94, 2.25, "Power Pivot for Excel деректер моделі")

    # ---------------- SLIDE 5: Тарихи динамика (2006-2026) ----------------
    s5 = prs.slides.add_slide(blank); set_bg(s5, LIGHT_BG)
    add_header(s5, "04 / ТАРИХИ ДИНАМИКА", "Мобильді желілер эволюциясы: 3G → 4G/LTE → 5G (2006–2026 жж.)", SUB, 5)
    add_img_box(s5, FIG / "fig1_kaz_vs_world_evolution.png", 0.55, 1.02, 12.2, 4.35)
    add_card(s5, 0.55, 5.50, 3.95, 1.45, "3G ДӘУІРІ (2006–2012 ЖЖ.)",
             "Қазақстанда 3G іске қосылды (2010 ж.). Трафик 0,0012 → 0,13 ГБ/ай, ал 1 ГБ бағасы $26,23 → $9,43 болды.", MUTED, WHITE, 11, 10)
    add_card(s5, 4.68, 5.50, 3.95, 1.45, "4G/LTE КЕҢЕЮІ (2013–2019 ЖЖ.)",
             "4G қамтуы 23,8%-дан 80,2%-ға өсті. Бейнестриминг есебінен трафик 0,36 → 5,52 ГБ/ай (+15 есе) артты.", CYAN, WHITE, 11, 10)
    add_card(s5, 8.81, 5.50, 3.95, 1.45, "COVID-19 ЖӘНЕ 5G (2020–2026 ЖЖ.)",
             "2020 ж. локдаунда +46% секіріс (8,05 ГБ/ай). 2024 ж. 5G қосылып, 2026 ж. трафик 29,50 ГБ/ай-ға жетті.", EMERALD, WHITE, 11, 10)

    # ---------------- SLIDE 6: Факторлық талдау, ToolPak & Solver ----------------
    s6 = prs.slides.add_slide(blank); set_bg(s6, LIGHT_BG)
    add_header(s6, "05 / ФАКТОРЛЫҚ ТАЛДАУ", "Корреляция (CORREL), Analysis ToolPak және Excel Solver", SUB, 6)
    add_img_box(s6, FIG / "fig2_correlation_drivers.png", 0.55, 1.05, 6.2, 4.15, "Орташа трафикке (ГБ/ай) әсер ететін негізгі факторлар корреляциясы")
    add_img_box(s6, SCR / "09_excel_toolpak_solver.png", 6.90, 1.05, 5.85, 2.75, "ToolPak OLS (R² = 0,667, F = 1725,35) және Solver")
    add_card(s6, 6.90, 3.92, 5.85, 1.28, "EXCEL ANALYSIS TOOLPAK (КӨПТІК РЕГРЕССИЯ)",
             "n = 4 305 бақылау, Multiple R = 0,817, R² = 0,6674, F = 1725,35 (p < 0,0001). Смартфондану (t = 28,15) және интернетпен қамту (t = 11,44) ең жоғары статистикалық маңыздылыққа ие.", CYAN, WHITE, 11, 9.8)
    add_card(s6, 0.55, 5.32, 12.2, 1.62, "EXCEL SOLVER (SIMPLEX LP): ҚР ӨҢІРЛЕРІ БОЙЫНША 5G/4G ИНВЕСТИЦИЯЛАРЫН ОҢТАЙЛАНДЫРУ (БЮДЖЕТ ≤ $500 МЛН)",
             "Мақсатты функция: MAX SUMPRODUCT(Бюджет_i, Трафик_тиімділігі_i) = +6 861 ПБ. Оңтайлы шешім: Алматы қ. — $160 млн, Астана қ. — $140 млн, Шымкент/Түркістан — $105 млн, Батыс ҚР — $35 млн, Орталық/Солтүстік ҚР — $30 млн, Шығыс ҚР — $30 млн. Бюджет толық игеріліп, максималды трафик өсімі қамтамасыз етілді.", EMERALD, WHITE, 11, 10)

    # ---------------- SLIDE 7: 10 Machine Learning әдісі ----------------
    s7 = prs.slides.add_slide(blank); set_bg(s7, LIGHT_BG)
    add_header(s7, "06 / МАШИНАЛЫҚ ОҚЫТУ КЕШЕНІ", "10 Machine Learning әдісінің архитектурасы және Power BI Star Schema", SUB, 7)
    add_img_box(s7, SCR / "pbi_00_model_view.png", 0.55, 1.05, 6.0, 5.85, "Power BI Model View: 18 кесте және Star Schema байланыстары")
    ml_rows = [
        ("1. Regression", "RandomForest / Linear", "R² = 0,806 (R²_log = 0,994)"),
        ("2. Clustering", "K-Means (k = 4)", "Silhouette = 0,384 (205 ел)"),
        ("3. Classification", "LogReg / Decision Tree", "Accuracy = 93,5% / 91,5%"),
        ("4. Assoc. Rules", "Apriori (mlxtend)", "Max Lift = 5,88; Conf = 83,8%"),
        ("5. Time Series", "ETS + ARIMA(1,2,1)", "MAPE (KAZ) = 14,13% (2027–2034)"),
        ("6. PCA", "2 компонент (Scaled)", "PC1+PC2 = 71,8% дисперсия"),
        ("7. Anomaly Det.", "Isolation Forest / Z-score", "173 аномалия (COVID-19 / 5G)"),
        ("8. Neural Net", "MLP (64, 32)", "Test Acc = 93,5% (Gap -0,38%)"),
        ("9. Naive Bayes", "GaussianNB", "Accuracy = 91,4%; F1 = 0,915"),
        ("10. k-NN", "KNeighbors (k=3,5,7,9)", "Оңтайлы k = 9: Acc = 91,4%"),
    ]
    add_table(s7, 6.72, 1.05, 6.03, 5.85, ["№ / Әдіс", "Алгоритм", "Негізгі нәтиже"], ml_rows, 9.8)

    # ---------------- SLIDE 8: Unsupervised ML (Clustering & PCA) ----------------
    s8 = prs.slides.add_slide(blank); set_bg(s8, LIGHT_BG)
    add_header(s8, "07 / МҰҒАЛІМСІЗ ОҚЫТУ (UNSUPERVISED ML)", "Кластерлеу (K-Means, k = 4) және PCA өлшемділікті азайту", SUB, 8)
    add_img_box(s8, SCR / "pbi_06_ml_clustering_pca.png", 0.55, 1.05, 7.6, 4.72, "Power BI (6-бет): PCA 2D проекциясы (71,8%) және K-Means кластерлері")
    add_card(s8, 0.55, 5.88, 7.6, 0.96, "PCA 2D КӨРСЕТКІШТЕРІ ЖӘНЕ СИЛУЭТ САПАСЫ",
             "PC1 + PC2 = 71,77% жиынтық дисперсияны түсіндіреді; K-Means (k = 4) Silhouette = 0,3839 (205 ел, 2024 ж.). Кластерлер орташа трафик бойынша 6,59-дан 36,18 ГБ/ай-ға дейін айқын жіктеледі.", CYAN, WHITE, 10.5, 9.5)
    clusters = [
        ("Cluster 0: Emerging (23 ел)", "Бастапқы мобильді нарықтар: төмен 4G/5G қамтуы, орташа трафик 6,6 ГБ/ай.", MUTED),
        ("Cluster 1: Developing 4G (41 ел)", "Белсенді 4G өсімі және қолжетімді тарифтер: 11,6 ГБ/ай.", AMBER),
        ("Cluster 2: Mature 4G/5G (74 ел)", "Жоғары трафик нарықтары (Қазақстан осы топта): 18,1 ГБ/ай.", CYAN),
        ("Cluster 3: Ultra-Digital 5G (67 ел)", "Жетекші 5G елдері (АҚШ, Оңт. Корея, Финляндия): 36,2 ГБ/ай.", EMERALD),
    ]
    for i, (t, b, c) in enumerate(clusters):
        add_card(s8, 8.32, 1.05 + i * 1.48, 4.43, 1.35, t, b, c, WHITE, 11, 9.8)

    # ---------------- SLIDE 9: Association Rules & Anomaly Detection ----------------
    s9 = prs.slides.add_slide(blank); set_bg(s9, LIGHT_BG)
    add_header(s9, "08 / ЗАҢДЫЛЫҚТАР ЖӘНЕ АНОМАЛИЯЛАР", "Apriori ассоциациялық ережелері және Isolation Forest аномалиялары", SUB, 9)
    add_card(s9, 0.55, 1.05, 5.9, 1.85, "APRIORI АССОЦИАЦИЯЛЫҚ ЕРЕЖЕЛЕРІ (MAX LIFT = 5,88)",
             "• {Has_5G + High_GDP} → {High_4G + High_Speed + UltraHigh_Traffic} (Conf = 89,5%, Lift = 5,88)\n• {High_4G + High_Speed + UltraHigh_Traffic} → {Has_5G + High_GDP} (Conf = 70,4%, Lift = 5,88; 30 ереже орт. Conf = 83,8%).", CYAN, WHITE, 11, 10)
    add_card(s9, 0.55, 3.05, 5.9, 1.85, "ISOLATION FOREST: 173 АНОМАЛИЯЛЫҚ БАҚЫЛАУ (4,02%)",
             "• 2020 ж. COVID-19 локдаун секірісі және 4G/5G іске қосу кезіндегі 2–3× өсу\n• Z-score/IQR (103) + Isolation Forest (173): барлығы 213 бірегей аномалия (4,95%), 63 ортақ расталды.", AMBER, WHITE, 11, 10)
    add_card(s9, 0.55, 5.05, 5.9, 1.85, "ПРАКТИКАЛЫҚ МАҢЫЗЫ",
             "Аномалияларды анықтау телеком-операторларға желілік жүктеме секірістерін алдын ала болжап, базалық станциялардың өткізу қабілетін уақтылы кеңейтуге мүмкіндік береді.", EMERALD, WHITE, 11, 10)
    add_img_box(s9, SCR / "pbi_09_ml_anomalies.png", 6.62, 1.05, 6.13, 3.88, "Power BI (9-бет): Жылдар бойынша аномалиялар және себептері")
    add_card(s9, 6.62, 5.05, 6.13, 1.85, "АНОМАЛИЯ СЕБЕПТЕРІН ТАЛДАУ (213 БАҚЫЛАУ)",
             "• 4G/5G іске қосу немесе статистикалық секіріс: 169 жағдай (79,34%)\n• Көпфакторлы ауытқу (Isolation Forest): 33 жағдай (15,49%)\n• Экстремалды трафик (7) және COVID-19 локдаун өсімі (4 жағдай)", CYAN, WHITE, 11, 10)

    # ---------------- SLIDE 10: Классификация модельдерін салыстыру ----------------
    s10 = prs.slides.add_slide(blank); set_bg(s10, LIGHT_BG)
    add_header(s10, "09 / МОДЕЛЬДЕРДІ САЛЫСТЫРУ", "Классификация модельдерін салыстыру (MLP, LogReg, DT, NB, k-NN)", SUB, 10)
    add_img_box(s10, FIG / "fig3_classifiers_benchmark.png", 0.55, 1.05, 12.2, 4.15)
    add_card(s10, 0.55, 5.35, 3.95, 1.60, "MLP (64, 32) ЖӘНЕ LOGISTIC REG.",
             "Accuracy = 93,5% (үздік нәтиже). MLP нейрондық желісінде Train = 93,1%, Test = 93,5% — артық үйрену (overfitting) жоқ.", EMERALD, WHITE, 11, 9.8)
    add_card(s10, 4.68, 5.35, 3.95, 1.60, "DECISION TREE ЖӘНЕ k-NN (k=9)",
             "Decision Tree Accuracy = 91,5%; k-NN ішінде k=3, 5, 7, 9 салыстырылып, оңтайлы k=9 кезінде 91,4% дәлдікке жетті.", CYAN, WHITE, 11, 9.8)
    add_card(s10, 8.81, 5.35, 3.95, 1.60, "GAUSSIAN NAIVE BAYES",
             "Accuracy = 91,4%, F1 = 0,915. Ықтималдықты бағалау жылдамдығы жоғары және Consumption_Tier кластарын сенімді ажыратады.", NAVY, WHITE, 11, 9.8)

    # ---------------- SLIDE 11: Power BI Дашбордтары (1-4 беттер) ----------------
    s11 = prs.slides.add_slide(blank); set_bg(s11, LIGHT_BG)
    add_header(s11, "10 / БИЗНЕС-АНАЛИТИКА (BI)", "Power BI интерактивті дашборды (11 беттік аналитикалық жүйе)", SUB, 11)
    add_img_box(s11, SCR / "pbi_01_executive_overview.png", 0.55, 1.05, 6.0, 2.85, "1-бет: Жалпы шолу (8 452 ЭБ / 8,45 ЗБ, 1 ГБ бағасы және өңірлер)")
    add_img_box(s11, SCR / "pbi_02_kazakhstan_cis.png", 6.75, 1.05, 6.0, 2.85, "2-бет: Қазақстан және ТМД (27,8 мың ПБ, 1 ГБ бағасы)")
    add_img_box(s11, SCR / "pbi_03_economic_drivers.png", 0.55, 4.05, 6.0, 2.85, "3-бет: Экономикалық факторлар (ЖІӨ vs Трафик, 205 ел)")
    add_img_box(s11, SCR / "pbi_04_networks_tariffs.png", 6.75, 4.05, 6.0, 2.85, "4-бет: 3G/4G/5G S-қисықтары және тарифтік пакеттер")

    # ---------------- SLIDE 12: Ұзақ мерзімді болжау (2027-2034) ----------------
    s12 = prs.slides.add_slide(blank); set_bg(s12, LIGHT_BG)
    add_header(s12, "11 / ҰЗАҚ МЕРЗІМДІ БОЛЖАУ", "Қазақстан мобильді трафигін 2027–2034 жж. болжау (ETS vs ARIMA)", SUB, 12)
    add_img_box(s12, SCR / "pbi_08_ml_timeseries_2034.png", 0.55, 1.05, 6.1, 3.55, "Power BI (8-бет): 2006–2034 жж. уақыттық қатар және болжам")
    fc_rows = [
        ("2027", "34,66 ГБ/ай", "34,46 ГБ/ай"),
        ("2028", "40,08 ГБ/ай", "40,44 ГБ/ай"),
        ("2030", "50,83 ГБ/ай", "51,38 ГБ/ай"),
        ("2032", "61,48 ГБ/ай", "62,33 ГБ/ай"),
        ("2034", "72,02 ГБ/ай", "73,28 ГБ/ай"),
    ]
    add_table(s12, 6.80, 1.05, 5.95, 2.40, ["Жыл", "Holt-Winters ETS", "ARIMA(1,2,1)"], fc_rows, 10)
    add_img_box(s12, FIG / "fig4_forecast_2027_2034.png", 6.80, 3.55, 5.95, 3.35)
    add_card(s12, 0.55, 4.75, 6.1, 2.15, "ВАЛИДАЦИЯ ЖӘНЕ НЕГІЗГІ ТҰЖЫРЫМ",
             "• Тарихи бақылау кесіндісінде (2023–2026 жж.) тексеру нәтижесі: MAPE (Қазақстан) = 14,13%.\n• 2026 ж. (29,5 ГБ/ай) деңгейінен 2034 ж. (72,0–73,3 ГБ/ай) дейін орташа тұтыну 2,45 есе артады — бұл 5G инфрақұрылымын кеңейтуді талап етеді.",
             EMERALD, WHITE, 11, 10)

    # ---------------- SLIDE 13: Power BI ML беттері және Стратегиялық жоспар ----------------
    s13 = prs.slides.add_slide(blank); set_bg(s13, LIGHT_BG)
    add_header(s13, "12 / ML ВИЗУАЛИЗАЦИЯСЫ ЖӘНЕ ШЕШІМ ЖОСПАРЫ", "Регрессия, Классификация, Бенчмарк және Стратегиялық жоспар", SUB, 13)
    add_img_box(s13, SCR / "pbi_05_ml_regression_nn.png", 0.55, 1.05, 6.0, 2.85, "5-бет: Регрессия (R²_log=0,994) және MLP оқыту қисығы")
    add_img_box(s13, SCR / "pbi_07_ml_classification_knn.png", 6.75, 1.05, 6.0, 2.85, "7-бет: Классификация, Naive Bayes, k-NN және Confusion Matrix")
    add_img_box(s13, SCR / "pbi_10_ml_rules_benchmark.png", 0.55, 4.05, 6.0, 2.85, "10-бет: Apriori ережелері және 10 ML әдісінің бенчмаркі")
    add_img_box(s13, SCR / "pbi_11_strategic_plan.png", 6.75, 4.05, 6.0, 2.85, "11-бет: 2026–2034 жж. стратегиялық шешімдер жоспары")

    # ---------------- SLIDE 14: Қорытынды және Стратегиялық ұсыныстар ----------------
    s14 = prs.slides.add_slide(blank); set_bg(s14, NAVY)
    add_header(s14, "13 / ҚОРЫТЫНДЫ ЖӘНЕ СТРАТЕГИЯЛЫҚ ЖОСПАР", "Негізгі қорытындылар және 2026–2034 жж. стратегиялық ұсыныстар", SUB, 14)
    # Fix header text color on dark slide
    for sh in s14.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.color.rgb == NAVY:
                        r.font.color.rgb = WHITE

    add_card(s14, 0.55, 1.08, 5.95, 2.55, "НЕЛІКТЕН МОБИЛЬДІ ТРАФИК 24 580 ЕСЕ ӨСТІ?",
             "1. 4G/5G қамтуының кеңеюі: трафикпен ең жоғары оң корреляция (r = +0,646).\n2. 1 ГБ бағасының 58,4 есе арзандауы: $26,23 → $0,45 (r = -0,342).\n3. Смартфондану (r = +0,585) және 2020 ж. COVID-19 цифрлық серпілісі.",
             CYAN, RGBColor(0x13, 0x2B, 0x4D), 12, 10.5)
    add_card(s14, 6.75, 1.08, 6.0, 2.55, "СТРАТЕГИЯЛЫҚ ҰСЫНЫСТАР (4 БАҒЫТ)",
             "1. 5G CapEx оңтайландыру: Solver үлгісімен $500M бюджетті тиімді бөлу (2030 ж. 65% 5G).\n2. Қолжетімді тарифтер: ауылдық өңірлерде 1 ГБ бағасын < $0,30 деңгейінде ұстау.\n3. Магистральды жаңарту: 2034 ж. 2,5× өсімге дайындық (85+ Мбит/с).\n4. Нақты уақыттағы мониторинг: Spark + Cassandra + Isolation Forest.",
             EMERALD, RGBColor(0x13, 0x2B, 0x4D), 12, 10.5)
    for sh in s14.shapes:
        if sh.has_text_frame and sh.top < Inches(4.0) and sh.top > Inches(1.0):
            for idx_p, p in enumerate(sh.text_frame.paragraphs):
                for r in p.runs:
                    r.font.color.rgb = CYAN if idx_p == 0 else WHITE

    add_kpi(s14, 0.55, 3.85, 3.9, 1.55, "93,5%", "Тұтыну санатын болжау дәлдігі", "MLPClassifier & LogisticRegression (Test)", CYAN)
    add_kpi(s14, 4.70, 3.85, 3.9, 1.55, "R² = 0,994", "Трафик көлемін модельдеу (log)", "Random Forest & MLPRegressor", EMERALD)
    add_kpi(s14, 8.85, 3.85, 3.9, 1.55, "72–73 ГБ", "2034 ж. Қазақстан болжамы", "ETS & ARIMA (орташа айлық трафик)", AMBER)

    thanks = s14.shapes.add_textbox(Inches(0.55), Inches(5.85), Inches(12.2), Inches(0.6))
    pt = thanks.text_frame.paragraphs[0]; pt.alignment = PP_ALIGN.CENTER
    rt = pt.add_run(); rt.text = "Назарларыңызға рахмет! Сұрақтарыңызға жауап беруге дайынмын."; rt.font.name = FONT; rt.font.size = Pt(20); rt.font.bold = True; rt.font.color.rgb = WHITE

    prs.save(OUT_PPTX)
    print(f"Saved 14-slide presentation -> {OUT_PPTX}")


if __name__ == "__main__":
    build()
