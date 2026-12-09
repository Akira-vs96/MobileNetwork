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


def resolve_img(directory: Path, stem: str):
    """Ищет изображение по имени без расширения (.png, .jpg, .jpeg)."""
    for ext in (".png", ".jpg", ".jpeg"):
        p = directory / f"{stem}{ext}"
        if p.exists():
            return p
    return None


def add_header(slide, sec_num, title, subtitle, page_no):
    # Верхняя акцентная полоса
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = CYAN
    bar.line.fill.background()

    # Метка раздела
    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.18), Inches(8.0), Inches(0.26))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = sec_num
    r.font.name = FONT
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = CYAN

    # Заголовок слайда
    tb2 = slide.shapes.add_textbox(Inches(0.55), Inches(0.42), Inches(12.2), Inches(0.48))
    p2 = tb2.text_frame.paragraphs[0]
    r2 = p2.add_run()
    r2.text = title
    r2.font.name = FONT
    r2.font.size = Pt(22)
    r2.font.bold = True
    r2.font.color.rgb = NAVY

    # Нижняя линия и футер
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(7.04), Inches(12.23), Inches(0.015))
    line.fill.solid()
    line.fill.fore_color.rgb = CARD_BORDER
    line.line.fill.background()

    ft = slide.shapes.add_textbox(Inches(0.55), Inches(7.10), Inches(10.5), Inches(0.25))
    pf = ft.text_frame.paragraphs[0]
    rf = pf.add_run()
    rf.text = f"Л.Н. Гумилев атындағы ЕҰУ  •  {subtitle}"
    rf.font.name = FONT
    rf.font.size = Pt(9.5)
    rf.font.color.rgb = MUTED

    pg = slide.shapes.add_textbox(Inches(11.8), Inches(7.10), Inches(0.98), Inches(0.25))
    ppg = pg.text_frame.paragraphs[0]
    ppg.alignment = PP_ALIGN.RIGHT
    rpg = ppg.add_run()
    rpg.text = f"{page_no} / 14"
    rpg.font.name = FONT
    rpg.font.size = Pt(9.5)
    rpg.font.bold = True
    rpg.font.color.rgb = NAVY


def add_kpi_card(slide, left, top, width, height, label, value, sub="", accent=CYAN):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    card.fill.solid()
    card.fill.fore_color.rgb = WHITE
    card.line.color.rgb = CARD_BORDER
    card.line.width = Pt(1)
    card.adjustments[0] = 0.06

    # Левая цветная полоска акцента
    strip = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top + 0.08), Inches(0.07), Inches(height - 0.16)
    )
    strip.fill.solid()
    strip.fill.fore_color.rgb = accent
    strip.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.08), Inches(width - 0.24), Inches(height - 0.14))
    tf = tb.text_frame
    tf.word_wrap = True

    p1 = tf.paragraphs[0]
    r1 = p1.add_run()
    r1.text = label
    r1.font.name = FONT
    r1.font.size = Pt(10.5)
    r1.font.bold = True
    r1.font.color.rgb = MUTED

    p2 = tf.add_paragraph()
    p2.space_before = Pt(2)
    r2 = p2.add_run()
    r2.text = value
    r2.font.name = FONT
    r2.font.size = Pt(22)
    r2.font.bold = True
    r2.font.color.rgb = NAVY

    if sub:
        p3 = tf.add_paragraph()
        p3.space_before = Pt(2)
        r3 = p3.add_run()
        r3.text = sub
        r3.font.name = FONT
        r3.font.size = Pt(9.5)
        r3.font.color.rgb = DARK_TXT


def add_box(slide, left, top, width, height, title, bullets, accent=CYAN, font_size=12):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    box.fill.solid()
    box.fill.fore_color.rgb = WHITE
    box.line.color.rgb = CARD_BORDER
    box.line.width = Pt(1)
    box.adjustments[0] = 0.04

    hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.36))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = accent
    hdr.line.fill.background()

    htb = slide.shapes.add_textbox(Inches(left + 0.14), Inches(top + 0.04), Inches(width - 0.28), Inches(0.28))
    hp = htb.text_frame.paragraphs[0]
    hr = hp.add_run()
    hr.text = title
    hr.font.name = FONT
    hr.font.size = Pt(12)
    hr.font.bold = True
    hr.font.color.rgb = WHITE

    btb = slide.shapes.add_textbox(
        Inches(left + 0.14), Inches(top + 0.42), Inches(width - 0.28), Inches(height - 0.48)
    )
    tf = btb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(5)
        if isinstance(item, tuple):
            lead, body = item
            r1 = p.add_run()
            r1.text = f"▸ {lead}: "
            r1.font.name = FONT
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = NAVY
            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = DARK_TXT
        else:
            r = p.add_run()
            r.text = f"▸ {item}"
            r.font.name = FONT
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_TXT


def add_image_fit(slide, img_path, left, top, max_w, max_h, caption=None):
    # Белая рамка-контейнер под изображение
    frame = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(max_w), Inches(max_h)
    )
    frame.fill.solid()
    frame.fill.fore_color.rgb = WHITE
    frame.line.color.rgb = CARD_BORDER
    frame.line.width = Pt(1)
    frame.adjustments[0] = 0.02

    pad = 0.08
    cap_h = 0.28 if caption else 0.0
    avail_w = max_w - 2 * pad
    avail_h = max_h - 2 * pad - cap_h

    if img_path and Path(img_path).exists():
        with PILImage.open(img_path) as im:
            w_px, h_px = im.size
        aspect = w_px / h_px
        if avail_w / avail_h > aspect:
            draw_h = avail_h
            draw_w = draw_h * aspect
        else:
            draw_w = avail_w
            draw_h = draw_w / aspect
        x = left + (max_w - draw_w) / 2
        y = top + pad + (avail_h - draw_h) / 2
        slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(draw_w), height=Inches(draw_h))
    else:
        tb = slide.shapes.add_textbox(Inches(left + 0.2), Inches(top + max_h / 2 - 0.2), Inches(max_w - 0.4), Inches(0.4))
        p = tb.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = f"[Сурет табылмады: {img_path}]"
        r.font.name = FONT
        r.font.size = Pt(11)
        r.font.color.rgb = MUTED

    if caption:
        ctb = slide.shapes.add_textbox(
            Inches(left + 0.1), Inches(top + max_h - cap_h), Inches(max_w - 0.2), Inches(cap_h)
        )
        cp = ctb.text_frame.paragraphs[0]
        cp.alignment = PP_ALIGN.CENTER
        cr = cp.add_run()
        cr.text = caption
        cr.font.name = FONT
        cr.font.size = Pt(9.5)
        cr.font.italic = True
        cr.font.color.rgb = MUTED


def add_table(slide, left, top, width, height, headers, rows, font_size=10.5):
    tbl_shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = tbl_shape.table

    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = h
        r.font.name = FONT
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE

    for i, row in enumerate(rows, start=1):
        bg = WHITE if i % 2 == 1 else LIGHT_BG
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(val)
            r.font.name = FONT
            r.font.size = Pt(font_size)
            r.font.bold = (j == 0)
            r.font.color.rgb = DARK_TXT


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # СЛАЙД 1 — ТИТУЛЬНЫЙ (Студент: Абинсериков Н.Н., Жетекшісі: Касекеева А.Б.)
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, NAVY)

    # Левая вертикальная акцентная полоса и геометрический блок справа
    bar = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.22), Inches(7.5))
    bar.fill.solid()
    bar.fill.fore_color.rgb = CYAN
    bar.line.fill.background()

    accent_box = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(9.35), Inches(0), Inches(3.983), Inches(7.5))
    accent_box.fill.solid()
    accent_box.fill.fore_color.rgb = RGBColor(0x10, 0x2A, 0x4C)
    accent_box.line.fill.background()

    # Шапка университета
    tb_uni = s1.shapes.add_textbox(Inches(0.8), Inches(0.65), Inches(8.2), Inches(0.95))
    tf_u = tb_uni.text_frame
    tf_u.word_wrap = True
    p_u1 = tf_u.paragraphs[0]
    r_u1 = p_u1.add_run()
    r_u1.text = "«Л.Н. ГУМИЛЕВ АТЫНДАҒЫ ЕУРАЗИЯ ҰЛТТЫҚ УНИВЕРСИТЕТІ» КеАҚ"
    r_u1.font.name = FONT
    r_u1.font.size = Pt(13)
    r_u1.font.bold = True
    r_u1.font.color.rgb = CYAN

    p_u2 = tf_u.add_paragraph()
    p_u2.space_before = Pt(4)
    r_u2 = p_u2.add_run()
    r_u2.text = "Ақпараттық технологиялар факультеті  •  Ақпараттық жүйелер кафедрасы\n6В06103 – Ақпараттық жүйелер (IV курс)  •  Курстық жобаны қорғау"
    r_u2.font.name = FONT
    r_u2.font.size = Pt(11.5)
    r_u2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    # Главный заголовок
    tb_t = s1.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(8.2), Inches(2.2))
    tf_t = tb_t.text_frame
    tf_t.word_wrap = True
    pt1 = tf_t.paragraphs[0]
    rt1 = pt1.add_run()
    rt1.text = "Мобильді интернет тұтыну көлемінің өзгерісін талдау және болжау"
    rt1.font.name = FONT
    rt1.font.size = Pt(34)
    rt1.font.bold = True
    rt1.font.color.rgb = WHITE

    pt2 = tf_t.add_paragraph()
    pt2.space_before = Pt(14)
    rt2 = pt2.add_run()
    rt2.text = "2006–2026 жж. жаһандық және қазақстандық деректерді Big Data (MongoDB, Spark, Cassandra), 10 ML әдісі және Power BI арқылы зерттеу мен 2034 ж. дейін болжау"
    rt2.font.name = FONT
    rt2.font.size = Pt(14)
    rt2.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)

    # Блок автора и научного руководителя
    tb_au = s1.shapes.add_textbox(Inches(0.8), Inches(5.15), Inches(8.2), Inches(1.5))
    tf_au = tb_au.text_frame
    tf_au.word_wrap = True
    for idx_a, (lbl, val) in enumerate([
        ("Орындаған:", "АЖ–41 тобының студенті Абинсериков Н.Н."),
        ("Ғылыми жетекшісі:", "аға оқытушы Касекеева А.Б."),
        ("Қала және жыл:", "Астана, 2026 ж."),
    ]):
        pa = tf_au.paragraphs[0] if idx_a == 0 else tf_au.add_paragraph()
        pa.space_after = Pt(6)
        ra1 = pa.add_run()
        ra1.text = f"{lbl} "
        ra1.font.name = FONT
        ra1.font.size = Pt(13.5)
        ra1.font.bold = True
        ra1.font.color.rgb = CYAN
        ra2 = pa.add_run()
        ra2.text = val
        ra2.font.name = FONT
        ra2.font.size = Pt(13.5)
        ra2.font.color.rgb = WHITE

    # Ключевые цифры проекта справа на титульном слайде
    hero_stats = [
        ("205 ел • 21 жыл", "4 305 ел-жыл + 420 ҚР өңірі", CYAN),
        ("24 580× өсім", "ҚР трафигі: 0,0012 → 29,50 ГБ/ай", EMERALD),
        ("10 ML әдісі", "MLP 93,5% • RF R²=0,8086", AMBER),
        ("72,0–73,3 ГБ/ай", "ҚР 2034 ж. болжамы (ETS / ARIMA)", CYAN),
    ]
    for i, (v, l, col) in enumerate(hero_stats):
        y0 = 1.15 + i * 1.42
        tb_s = s1.shapes.add_textbox(Inches(9.75), Inches(y0), Inches(3.25), Inches(1.15))
        tfs = tb_s.text_frame
        tfs.word_wrap = True
        ps1 = tfs.paragraphs[0]
        rs1 = ps1.add_run()
        rs1.text = v
        rs1.font.name = FONT
        rs1.font.size = Pt(22)
        rs1.font.bold = True
        rs1.font.color.rgb = col
        ps2 = tfs.add_paragraph()
        ps2.space_before = Pt(3)
        rs2 = ps2.add_run()
        rs2.text = l
        rs2.font.name = FONT
        rs2.font.size = Pt(11.5)
        rs2.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    # =========================================================================
    # СЛАЙД 2 — ӨЗЕКТІЛІГІ, МАҚСАТЫ ЖӘНЕ 20 ЖЫЛДЫҚ ЭВОЛЮЦИЯ
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, LIGHT_BG)
    add_header(s2, "01 • КІРІСПЕ", "Зерттеу өзектілігі және мобильді трафик эволюциясы (2006–2026)", "Жобаның мақсаты мен ауқымы", 2)

    add_kpi_card(s2, 0.55, 1.05, 2.95, 1.15, "ҚР орташа трафигі (2026)", "29,50 ГБ/ай", "2006 ж. 0,0012 ГБ → 24 580× өсім", CYAN)
    add_kpi_card(s2, 3.65, 1.05, 2.95, 1.15, "1 ГБ бағасы (Әлем)", "$27,75 → $0,48", "58,3 есе арзандау (2006–2026)", EMERALD)
    add_kpi_card(s2, 6.75, 1.05, 2.95, 1.15, "1 ГБ бағасы (Қазақстан)", "$26,23 → $0,45", "58,4 есе арзандау (2006–2026)", AMBER)
    add_kpi_card(s2, 9.85, 1.05, 2.93, 1.15, "Зерттеу ауқымы", "4 305 бақылау", "205 ел × 21 ж. + ҚР 20 өңірі (420)", NAVY)

    add_image_fit(
        s2, resolve_img(FIG, "fig1_kaz_vs_world_evolution"),
        0.55, 2.38, 7.85, 4.48,
        "Сурет 1.1. Қазақстан және әлемдік орташа мобильді интернет трафигінің эволюциясы (2006–2026 жж.)"
    )
    add_box(
        s2, 8.58, 2.38, 4.20, 4.48,
        "Мақсат және 3 технологиялық дәуір",
        [
            ("Мақсат", "2006–2026 жж. деректері негізінде трафик драйверлерін бағалап, 2034 ж. дейін болжау платформасын құру."),
            ("3G дәуірі (2006–2012)", "ҚР-да 0,0012 → 0,134 ГБ/ай, негізінен мәтіндік және жеңіл веб-трафик."),
            ("4G/LTE (2013–2019)", "Бейнестриминг пен смартфондану есебінен 0,36 → 5,52 ГБ/ай (15,2× өсім)."),
            ("COVID-19 & 5G (2020–2026)", "2020 ж. +46% секіріс (8,05 ГБ/ай), 5G енгізумен 29,50 ГБ/ай және 6 678,5 ПБ/жыл."),
        ],
        accent=NAVY, font_size=11.5
    )

    # =========================================================================
    # СЛАЙД 3 — BIG DATA АРХИТЕКТУРАСЫ ЖӘНЕ ТЕХНОЛОГИЯЛЫҚ СТЕК
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    set_bg(s3, LIGHT_BG)
    add_header(s3, "02 • АРХИТЕКТУРА", "Полиглотты Big Data және BI аналитикалық конвейері", "End-to-End деректер инженериясы", 3)

    stages = [
        ("1. Дереккөздер", "6 ашық дереккөз\nCSV, XLSX, JSON, PDF\nWorld Bank API, ITU,\nҚР СЖРА ҰСБ", NAVY),
        ("2. Excel ETL", "Power Query (7 сұраныс)\nPower Pivot моделі\nAnalysis ToolPak (OLS)\nExcel Solver ($500M)", CYAN),
        ("3. Big Data (Docker)", "MongoDB: 9 177 құжат\nApache Spark 3.5.3\nApache Cassandra 4.1\n(15 уақыттық/ML кесте)", EMERALD),
        ("4. Machine Learning", "Python 3.10\n10 міндетті ML әдісі\n12 CSV витринасы\nВалидация + Бенчмарк", AMBER),
        ("5. Power BI (BI)", "Star Schema (19 кесте)\n74 DAX өлшемі\n11 интерактивті бет\n2027–2034 жж. болжамы", NAVY),
    ]
    for i, (st_title, st_body, col) in enumerate(stages):
        x = 0.55 + i * 2.48
        box = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.15), Inches(2.30), Inches(2.45))
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = col
        box.line.width = Pt(2)
        box.adjustments[0] = 0.06

        hdr = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(1.15), Inches(2.30), Inches(0.42))
        hdr.fill.solid()
        hdr.fill.fore_color.rgb = col
        hdr.line.fill.background()

        ht = s3.shapes.add_textbox(Inches(x + 0.1), Inches(1.20), Inches(2.10), Inches(0.32))
        hp = ht.text_frame.paragraphs[0]
        hp.alignment = PP_ALIGN.CENTER
        hr = hp.add_run()
        hr.text = st_title
        hr.font.name = FONT
        hr.font.size = Pt(12)
        hr.font.bold = True
        hr.font.color.rgb = WHITE

        bt = s3.shapes.add_textbox(Inches(x + 0.12), Inches(1.68), Inches(2.06), Inches(1.80))
        tf = bt.text_frame
        tf.word_wrap = True
        bp = tf.paragraphs[0]
        bp.alignment = PP_ALIGN.CENTER
        br = bp.add_run()
        br.text = st_body
        br.font.name = FONT
        br.font.size = Pt(11.5)
        br.font.color.rgb = DARK_TXT

    add_table(
        s3, 0.55, 3.85, 12.23, 2.95,
        ["Қабат", "Технология / Құрал", "Жобадағы рөлі және негізгі нәтижесі"],
        [
            ["Кестелік ETL & OLAP", "Excel 365, Power Query, Power Pivot", "7 сұраныс (Unpivot/Pivot/Merge/Group By), 4 305 жол × 38 баған, 14 график."],
            ["Құжаттық NoSQL", "MongoDB (telecom_bigdata)", "9 177 құжат: raw_mobile_usage (4 305), network_tariff_docs (4 452), kz_regions (420)."],
            ["Үлестірілген есептеу", "Apache Spark 3.5.3 (Master + Worker)", "Window-функциялар арқылы YoY трафик өсімі және Digital Readiness Index есептеу."],
            ["Бағандық NoSQL", "Apache Cassandra 4.1 (mobile_analytics)", "15 кесте: уақыттық қатарлар (mobile_usage_ts, kz_regions_ts) және 12 ML нәтижесі."],
            ["ML & BI", "Python (scikit-learn, statsmodels) + Power BI", "10 ML әдісі (13 модель бенчмаркы), 19 кестелі Star Schema, 74 DAX өлшемі."],
        ],
        font_size=11
    )

    # =========================================================================
    # СЛАЙД 4 — ДЕРЕКТЕРДІ ЖИНАУ ЖӘНЕ POWER QUERY ETL
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    set_bg(s4, LIGHT_BG)
    add_header(s4, "03 • ДЕРЕКТЕРДІ ӨҢДЕУ", "Көпкөзді деректерді жинау, Power Query ETL және Pivot талдауы", "2-тарау: Құрылымдау және бастапқы өңдеу", 4)

    add_box(
        s4, 0.55, 1.05, 5.25, 5.80,
        "Power Query (M тілі) ETL-операциялары",
        [
            ("6 дереккөз", "World Bank API (CSV/XLSX), ITU/Ericsson (XLSX/JSON), ҚР СЖРА ҰСБ (XLSX/PDF)."),
            ("Құрылымды түрлендіру", "Wide → Long (Unpivot Other Columns), Stacked → Wide (Pivot Column), тарифті бөлу (Split by '|')."),
            ("Тазалау", "Агрегаттарды сүзу (205 мемлекет), Remove Duplicates, Fill Down, қатаң типтер."),
            ("Шартты жіктеу", "Consumption_Tier: Low (2 038), Medium (766), High (807), Ultra-High (694)."),
            ("Агрегация (Group By)", "7 жаһандық макроөңір × 21 жыл = 147 жолдық витрина."),
            ("Жаһандық жиынтық", "8 451 619 ПБ (8,45 ЗБ), оның 86,9%-ы 2021–2026 жылдарға тиесілі."),
        ],
        accent=NAVY, font_size=12
    )
    add_image_fit(
        s4, resolve_img(SCR, "07_excel_pivot_table_chart") or resolve_img(SCR, "02_excel_formulas_stats"),
        5.98, 1.05, 6.80, 5.80,
        "Сурет 2.8. Өңірлер мен кезеңдер бойынша жиынтық кесте (Pivot Table) және диаграмма"
    )

    # =========================================================================
    # СЛАЙД 5 — СТАТИСТИКАЛЫҚ ЖӘНЕ КОРРЕЛЯЦИЯЛЫҚ ТАЛДАУ
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    set_bg(s5, LIGHT_BG)
    add_header(s5, "04 • СТАТИСТИКА", "Мобильді трафик динамикасының негізгі корреляциялық драйверлері", "2-тарау: Excel формулалары мен корреляция", 5)

    add_image_fit(
        s5, resolve_img(FIG, "fig2_correlation_drivers"),
        0.55, 1.05, 7.35, 5.80,
        "Сурет 2.7. Орташа айлық мобильді трафикпен (ГБ/ай) корреляция коэффициенттері (N = 4 305)"
    )
    add_box(
        s5, 8.08, 1.05, 4.70, 3.15,
        "Негізгі аналитикалық қорытындылар",
        [
            ("Уақыт прогресі (r = +0,684)", "Жыл сайынғы технологиялық дамудың тұрақты оң тренді."),
            ("4G/5G қамтуы (r = +0,646)", "Жоғары жылдамдықты желілер трафиктің басты инфрақұрылымдық драйвері."),
            ("Смартфондану (r = +0,585)", "Құрылғылар паркінің кеңеюі бейнетрафикті арттырады."),
            ("1 ГБ бағасы (r = -0,342)", "Тарифтердің арзандауы тұтынуды тікелей ынталандырады."),
        ],
        accent=EMERALD, font_size=11.5
    )
    add_table(
        s5, 8.08, 4.38, 4.70, 2.47,
        ["Көрсеткіш (N=4 305)", "Орташа", "Медиана", "P90"],
        [
            ["Трафик (ГБ/ай)", "7,08", "1,36", "22,00"],
            ["1 ГБ бағасы ($)", "7,25", "3,08", "19,59"],
            ["4G/5G қамтуы (%)", "43,38", "46,68", "93,47"],
            ["Интернет (%)", "50,64", "54,00", "91,30"],
        ],
        font_size=10.5
    )

    # =========================================================================
    # СЛАЙД 6 — EXCEL ANALYSIS TOOLPAK (6-ФАКТОРЛЫ OLS) & SOLVER ($500M)
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    set_bg(s6, LIGHT_BG)
    add_header(s6, "05 • РЕГРЕССИЯ ЖӘНЕ ОҢТАЙЛАНДЫРУ", "Excel Analysis ToolPak (6-факторлы OLS) және Solver ($500M 5G)", "2-тарау: Эконометрикалық модель және CapEx бөлу", 6)

    add_kpi_card(s6, 0.55, 1.05, 2.95, 1.12, "6-факторлы OLS R²", "0,8992", "Multiple R = 0,9483 • Adj R² = 0,8990", CYAN)
    add_kpi_card(s6, 3.65, 1.05, 2.95, 1.12, "Фишер критерийі (F)", "6 389,17", "SE = 0,9791 • n = 4 305 (p < 0,0001)", EMERALD)
    add_kpi_card(s6, 6.75, 1.05, 2.95, 1.12, "Solver 5G бюджеті ($E$29)", "$500 млн", "Simplex LP • ҚР 6 макроөңірі", AMBER)
    add_kpi_card(s6, 9.85, 1.05, 2.93, 1.12, "Мақсатты өсім ($F$29)", "+6 861 ПБ", "Алматы $160M • Астана $140M • Шымкент $105M", NAVY)

    add_image_fit(
        s6, resolve_img(SCR, "09_excel_toolpak_solver"),
        0.55, 2.35, 7.65, 4.50,
        "Сурет 2.9. 6-факторлы регрессия хаттамасы (t: Log_Pop=99,41; Smartphone=45,66; Internet=19,40; 4G/5G=15,06)"
    )
    add_image_fit(
        s6, resolve_img(SCR, "13_excel_solver_dialog"),
        8.38, 2.35, 4.40, 4.50,
        "Сурет 2.10. Excel Solver (Simplex LP) параметрлері: $F$29 → Max, $E$29 <= $500M"
    )

    # =========================================================================
    # СЛАЙД 7 — ML БЛОК 1: РЕГРЕССИЯ, КЛАССИФИКАЦИЯ, NEURAL NET, NB, k-NN
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    set_bg(s7, LIGHT_BG)
    add_header(s7, "06 • MACHINE LEARNING (1/3)", "Трафикті болжау (Регрессия) және тұтыну кластарын жіктеу", "3-тарау: 10 ML әдісінің салыстырмалы нәтижелері", 7)

    add_image_fit(
        s7, resolve_img(FIG, "fig3_classifiers_benchmark"),
        0.55, 1.05, 7.45, 3.85,
        "Сурет 3.5. Классификация модельдерінің дәлдігі мен F1-score салыстыруы (Test n = 861)"
    )
    add_box(
        s7, 8.18, 1.05, 4.60, 5.80,
        "Регрессия және Классификация метрикалары",
        [
            ("RandomForestRegressor", "R² = 0,8086, R²_log = 0,9935, MAE = 789,83 ПБ (Linear R²=0,2643, Ridge R²=0,2636)."),
            ("MLP (64, 32) Нейрожелі", "Test Accuracy = 93,50%, Train = 93,12% (Overfit Gap = -0,0038); MLPRegressor R²_log = 0,9952."),
            ("Logistic Regression", "Accuracy = 93,50%, F1 = 0,9354 (4 класс: Low, Medium, High, Ultra-High)."),
            ("Decision Tree", "Accuracy = 91,52%, F1 = 0,9144 — 4G/5G және тариф бойынша түсінікті ережелер."),
            ("Gaussian Naive Bayes", "Accuracy = 91,41%, Precision = 0,9183, Recall = 0,9141, F1 = 0,9153."),
            ("k-NN (k = 3, 5, 7, 9)", "Оңтайлы k = 9: Accuracy = 91,41%, F1 = 0,9149 (k=3: 89,90%)."),
        ],
        accent=NAVY, font_size=11.5
    )
    add_kpi_card(s7, 0.55, 5.10, 2.38, 1.75, "Үздік регрессия (RF)", "R² = 0,8086", "R²_log = 0,9935\nMAE = 789,83 ПБ", CYAN)
    add_kpi_card(s7, 3.08, 5.10, 2.38, 1.75, "Үздік классификация", "93,50%", "MLP (64, 32) және\nLogisticRegression", EMERALD)
    add_kpi_card(s7, 5.61, 5.10, 2.39, 1.75, "Балама модельдер", "91,4–91,5%", "DecisionTree, k-NN (k=9)\nжәне GaussianNB", AMBER)

    # =========================================================================
    # СЛАЙД 8 — ML БЛОК 2: K-MEANS КЛАСТЕРЛЕУ, PCA ЖӘНЕ APRIORI
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    set_bg(s8, LIGHT_BG)
    add_header(s8, "07 • MACHINE LEARNING (2/3)", "Кластерлеу (K-Means), PCA және Apriori ассоциациялық ережелері", "3-тарау: Нарық сегментациясы және заңдылықтар", 8)

    add_box(
        s8, 0.55, 1.05, 5.15, 3.10,
        "K-Means (k = 4) және PCA (2 компонент)",
        [
            ("K-Means таңдауы", "Sil(k=2)=0,4634, Sil(k=3)=0,4276, Sil(k=4)=0,3839 → 4 кластер (23 / 41 / 74 / 67 ел)."),
            ("Қазақстан профилі", "Cluster 2 («Mature High-Traffic Markets», 74 ел, 19,92 ГБ/ай — 5G көшбасшыларына өту шегі)."),
            ("PCA өлшемділік", "PC1 (51,68%) + PC2 (20,09%) = 71,77% дисперсияны сақтайды."),
        ],
        accent=CYAN, font_size=11.5
    )
    add_box(
        s8, 0.55, 4.30, 5.15, 2.55,
        "Apriori ассоциациялық ережелері (15 бірегей ереже)",
        [
            ("Жалпы метрика", "15 бірегей ереже, Max Lift = 5,8212, Avg Confidence = 82,7%."),
            ("№1 ереже (Lift 5,82)", "{Has_5G, High_GDP} ⇒ {High_Download_Speed, UltraHigh_Traffic_User} (Conf = 90%)."),
            ("Тариф әсері (Lift 5,38)", "{Has_5G, Low_Cost_1GB} ⇒ {High_4G_Coverage, UltraHigh_Traffic_User} (Conf = 85%)."),
        ],
        accent=EMERALD, font_size=11.5
    )
    add_image_fit(
        s8, resolve_img(SCR, "pbi_10_ml_rules_benchmark"),
        5.88, 1.05, 6.90, 5.80,
        "Сурет 4.11. 15 бірегей Apriori ережесі (Max Lift = 5,82) және 10 ML әдісінің салыстырмалы бенчмаркы"
    )

    # =========================================================================
    # СЛАЙД 9 — ML БЛОК 3: АНОМАЛИЯЛАРДЫ АНЫҚТАУ (ISOLATION FOREST & Z-SCORE)
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    set_bg(s9, LIGHT_BG)
    add_header(s9, "08 • MACHINE LEARNING (3/3)", "Нарықтық аномалияларды анықтау (Isolation Forest vs Z-score/IQR)", "3-тарау: Трафик секірістерінің мониторингі", 9)

    add_kpi_card(s9, 0.55, 1.05, 2.95, 1.10, "Бірегей аномалиялар", "196 (4,55%)", "2006 ж. YoY алынып тасталған", NAVY)
    add_kpi_card(s9, 3.65, 1.05, 2.95, 1.10, "Isolation Forest", "164 (3,81%)", "Көпфакторлы ауытқулар", CYAN)
    add_kpi_card(s9, 6.75, 1.05, 2.95, 1.10, "Статистикалық Z/IQR", "101 жазба", "Екі әдіс сәйкестігі: 69 жазба", EMERALD)
    add_kpi_card(s9, 9.85, 1.05, 2.93, 1.10, "Басты себеп", "37,76% (74)", "4G/5G іске қосу серпілісі", AMBER)

    add_image_fit(
        s9, resolve_img(SCR, "pbi_09_ml_anomalies"),
        0.55, 2.32, 8.20, 4.53,
        "Сурет 4.10. Жылдар мен себептер бойынша аномалиялар үлестірімі (Power BI 9-бет)"
    )
    add_box(
        s9, 8.93, 2.32, 3.85, 4.53,
        "Аномалия себептерінің құрылымы",
        [
            ("4G/5G іске қосу (37,76%)", "74 жазба — жаңа буын желілері іске қосылғандағы күрт өсім."),
            ("Ерте база әсері (30,61%)", "60 жазба — 2007–2012 жж. төмен базадан пайыздық секіріс."),
            ("Көпфакторлы ауытқу (23,98%)", "47 жазба — Isolation Forest анықтаған ерекше нарықтар."),
            ("COVID-19 локдаун (4,08%)", "8 жазба — 2020 ж. қашықтан жұмыс/оқу жүктемесі (+46% ҚР)."),
            ("Практикалық мән", "Spark + Cassandra + Isolation Forest арқылы <5 мин ерте ескерту."),
        ],
        accent=NAVY, font_size=11.2
    )

    # =========================================================================
    # СЛАЙД 10 — УАҚЫТТЫҚ ҚАТАРЛАР: 2027–2034 ЖЖ. БОЛЖАМ
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    set_bg(s10, LIGHT_BG)
    add_header(s10, "09 • БОЛЖАУ (TIME SERIES)", "Қазақстан мобильді трафигінің 2027–2034 жж. болжамы (ETS & ARIMA)", "3-тарау: Уақыттық қатарларды модельдеу", 10)

    add_kpi_card(s10, 0.55, 1.05, 2.95, 1.10, "ETS болжамы (2034, ҚР)", "72,02 ГБ/ай", "Holt-Winters демпфирленген тренд", NAVY)
    add_kpi_card(s10, 3.65, 1.05, 2.95, 1.10, "ARIMA(1,2,1) (2034, ҚР)", "73,28 ГБ/ай", "2026 ж. деңгейінен ~2,48× өсім", EMERALD)
    add_kpi_card(s10, 6.75, 1.05, 2.95, 1.10, "95% сенімділік дәлізі", "56,81 – 89,76", "ГБ/ай (2034 ж. ARIMA интервалы)", CYAN)
    add_kpi_card(s10, 9.85, 1.05, 2.93, 1.10, "Валидация MAPE (ҚР)", "14,13%", "2023–2026 жж. ретро-тексеру", AMBER)

    add_image_fit(
        s10, resolve_img(FIG, "fig4_forecast_2027_2034"),
        0.55, 2.32, 7.95, 4.53,
        "Сурет 3.4. Қазақстан мобильді трафигінің 2027–2034 жж. болжамдық траекториясы (95% ДИ)"
    )
    add_table(
        s10, 8.68, 2.32, 4.10, 4.53,
        ["Жыл", "ETS (ГБ/ай)", "ARIMA (ГБ/ай)"],
        [
            ["2027", "34,66", "34,46"],
            ["2028", "40,08", "40,44"],
            ["2029", "45,47", "45,46"],
            ["2030", "50,83", "51,38"],
            ["2031", "56,17", "56,47"],
            ["2032", "61,48", "62,33"],
            ["2033", "66,76", "67,46"],
            ["2034", "72,02", "73,28"],
        ],
        font_size=11
    )

    # =========================================================================
    # СЛАЙД 11 — POWER BI ДАШБОРД: ЖАҺАНДЫҚ ШОЛУ
    # =========================================================================
    s11 = prs.slides.add_slide(blank)
    set_bg(s11, LIGHT_BG)
    add_header(s11, "10 • POWER BI ВИЗУАЛИЗАЦИЯСЫ", "Интерактивті дашборд: жаһандық трафик және тариф динамикасы", "4-тарау: 11 беттік аналитикалық есеп", 11)

    add_image_fit(
        s11, resolve_img(SCR, "pbi_01_executive_overview"),
        0.55, 1.05, 8.75, 5.80,
        "Сурет 4.3. Power BI 1-беті: 8,45 ЗБ жиынтық трафик, 1 ГБ бағасы және ТОП елдер"
    )
    add_box(
        s11, 9.48, 1.05, 3.30, 5.80,
        "Негізгі инсайттар",
        [
            ("8,45 ЗБ трафик", "2006–2026 жж. жиынтығы (8 451,62 ЭБ)."),
            ("Өңірлік көшбасшы", "East Asia & Pacific (3,04 млн ПБ) және Europe & Central Asia (1,71 млн ПБ)."),
            ("ҚР позициясы", "Жиынтық 27,8 мың ПБ, ТМД трафигіндегі үлесі — 7,6%."),
            ("Динамикалық сүзгі", "Жыл сүзгісі арқылы кез келген жылдың нақты кесіндісін алуға болады."),
        ],
        accent=CYAN, font_size=11.5
    )

    # =========================================================================
    # СЛАЙД 12 — POWER BI: КЛАССИФИКАЦИЯ ЖӘНЕ 2034 БОЛЖАМ БЕТТЕРІ
    # =========================================================================
    s12 = prs.slides.add_slide(blank)
    set_bg(s12, LIGHT_BG)
    add_header(s12, "11 • POWER BI: ML ВИЗУАЛИЗАЦИЯСЫ", "Классификация матрицасы (n=861) және 2027–2034 жж. болжам беті", "4-тарау: ML модельдерін BI ортасында талдау", 12)

    add_image_fit(
        s12, resolve_img(SCR, "pbi_07_ml_classification_knn"),
        0.55, 1.05, 6.02, 5.80,
        "Сурет 4.9. 7-бет: LogisticRegression (93,50%), k-NN (k=9) және GaussianNB"
    )
    add_image_fit(
        s12, resolve_img(SCR, "pbi_08_ml_timeseries_2034"),
        6.76, 1.05, 6.02, 5.80,
        "Сурет 4.12. 8-бет: ҚР уақыттық қатары және ETS/ARIMA 2034 болжамы (MAPE 14,13%)"
    )

    # =========================================================================
    # СЛАЙД 13 — POWER BI ДЕРЕКТЕР МОДЕЛІ (19 КЕСТЕ / 74 DAX)
    # =========================================================================
    s13 = prs.slides.add_slide(blank)
    set_bg(s13, LIGHT_BG)
    add_header(s13, "12 • ДЕРЕКТЕР МОДЕЛІ (STAR SCHEMA)", "Power BI жұлдызды деректер моделі: 19 кесте және 74 DAX өлшемі", "4-тарау: Реляциялық байланыстар және DAX", 13)

    add_kpi_card(s13, 0.55, 1.05, 2.95, 1.10, "Модель кестелері", "19 кесте", "Dim_*, Fact_*, 12 ML_*, 2 Strat_*", NAVY)
    add_kpi_card(s13, 3.65, 1.05, 2.95, 1.10, "DAX өлшемдері", "74 өлшем", "Динамикалық KPI және кросс-сүзу", CYAN)
    add_kpi_card(s13, 6.75, 1.05, 2.95, 1.10, "Дашборд беттері", "11 бет", "Шолу, ҚР/ТМД, ML, Болжам, Стратегия", EMERALD)
    add_kpi_card(s13, 9.85, 1.05, 2.93, 1.10, "Байланыс типі", "1:* (Star)", "Dim_Country, Dim_Calendar, Dim_Region", AMBER)

    add_image_fit(
        s13, resolve_img(SCR, "pbi_00_model_view"),
        0.55, 2.32, 8.20, 4.53,
        "Сурет 4.1. Power BI Desktop ортасындағы 19 кестеден тұратын Star Schema деректер моделі"
    )
    add_box(
        s13, 8.93, 2.32, 3.85, 4.53,
        "Модель құрылымы (19 кесте)",
        [
            ("3 анықтамалық (Dim_*)", "Dim_Country (205 ел), Dim_Calendar (2006–2034), Dim_Region (7 өңір)."),
            ("2 фактілер кестесі", "Fact_Mobile_Usage (4 305 жол), Fact_Group_By (147 жол)."),
            ("12 ML витринасы", "ML_00_Benchmark .. ML_10_kNN (барлық 10 алгоритм нәтижесі)."),
            ("2 стратегиялық кесте", "Strat_Action_Plan (5 бағыт) және Strat_Scenarios (3 сценарий)."),
            ("74 DAX өлшемі", "Total Traffic (EB), KAZ Share in CIS (7,6%), Anomaly Rate (4,55%), ETS/ARIMA 2034."),
        ],
        accent=NAVY, font_size=11.2
    )

    # =========================================================================
    # СЛАЙД 14 — СТРАТЕГИЯЛЫҚ ЖОСПАР (5 БАҒЫТ) ЖӘНЕ ҚОРЫТЫНДЫ
    # =========================================================================
    s14 = prs.slides.add_slide(blank)
    set_bg(s14, LIGHT_BG)
    add_header(s14, "13 • СТРАТЕГИЯ ЖӘНЕ ҚОРЫТЫНДЫ", "2026–2034 жж. 5G және желіні дамытудың 5 стратегиялық бағыты", "5-тарау: Стратегиялық жоспар және сценарийлер", 14)

    add_box(
        s14, 0.55, 1.05, 5.60, 5.80,
        "ҚР телекоммуникациясын дамытудың 5 негізгі бағыты",
        [
            ("1. 5G инфрақұрылымын кеңейту (2026–2030)", "Solver бюджеті $500M (Алматы/Астана/Шымкент + облыстар) → 2030 ж. 5G қамтуы ≥65%, +6 861 ПБ."),
            ("2. Тарифтік саясат және қолжетімділік (2026–2028)", "Ауылдық жерлерде шексіз тарифтерді субсидиялау, әлеуметтік-білім ресурстарына нөлдік тариф → 1 ГБ < $0,30."),
            ("3. Желі өткізу қабілетін арттыру (2027–2032)", "ВОЛС магистральдарын жаңарту және 4G/5G Carrier Aggregation → орташа жылдамдық ≥85 Мбит/с."),
            ("4. Аномалияларды нақты уақытта бақылау (2026–2027)", "Apache Spark + Cassandra + Isolation Forest негізінде автоматты мониторинг → реакция < 5 мин."),
            ("5. Цифрлық сауаттылық және B2B экожүйе (2026–2030)", "Өңірлік цифрлық хабтарды дамыту және шағын бизнесті мобильді сервистерге тарту."),
        ],
        accent=NAVY, font_size=11.3
    )
    add_image_fit(
        s14, resolve_img(SCR, "pbi_11_strategic_plan"),
        6.32, 1.05, 6.46, 4.15,
        "Сурет 4.13. Power BI 11-беті: стратегиялық жоспар және 2034 ж. сценарийлік талдау"
    )
    add_kpi_card(s14, 6.32, 5.38, 2.05, 1.47, "Консервативті", "58,40 ГБ/ай", "5G 48% • $0,38/ГБ\nАрна толу тәуекелі", AMBER)
    add_kpi_card(s14, 8.52, 5.38, 2.05, 1.47, "Базалық тренд", "72,65 ГБ/ай", "5G 68% • $0,28/ГБ\nETS / ARIMA ортасы", CYAN)
    add_kpi_card(s14, 10.72, 5.38, 2.06, 1.47, "Жеделдетілген 5G", "86,90 ГБ/ай", "5G 85% • $0,19/ГБ\nОңтайлы тепе-теңдік", EMERALD)

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    print(f"Presentation successfully generated: {OUT_PPTX} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    build()