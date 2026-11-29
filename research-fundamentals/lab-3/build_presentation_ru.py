#!/usr/bin/env python3
"""Русская версия презентации (v2) по статье Liang et al., ACM CCS 2024.

Простые штатные стили PowerPoint: Title Slide, Title and Content,
Two Content, Title Only. Без анимаций и подписей «Adapted from».
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.chart.data import CategoryChartData
from pptx.oxml.xmlchemy import OxmlElement

OUT = "WCP_HCache_presentation_v2_ru.pptx"

BLUE = RGBColor(0x44, 0x72, 0xC4)
LIGHT_BLUE = RGBColor(0xD9, 0xE2, 0xF3)
VERY_LIGHT = RGBColor(0xF2, 0xF6, 0xFC)
DARK = RGBColor(0x26, 0x26, 0x26)
GRAY = RGBColor(0x59, 0x59, 0x59)
GRID = RGBColor(0xD9, 0xD9, 0xD9)

FONT = "Calibri"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

TITLE_L, TITLE_T, TITLE_W = 0.75, 0.42, 11.83
BODY_L, BODY_T, BODY_W, BODY_H = 0.85, 1.55, 11.63, 5.20
COL_W, COL_R = 5.55, 6.95


def add_slide(layout_idx, title, idx, title_size=26):
    s = prs.slides.add_slide(prs.slide_layouts[layout_idx])
    if title is not None:
        ph = s.shapes.title
        ph.left, ph.top = Inches(TITLE_L), Inches(TITLE_T)
        ph.width, ph.height = Inches(TITLE_W), Inches(0.85)
        tf = ph.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = title
        r.font.name = FONT
        r.font.size = Pt(title_size)
        r.font.bold = True
        r.font.color.rgb = BLUE
    for ph in s.placeholders:
        if ph.placeholder_format.idx == 12:
            ph.left, ph.top = Inches(11.95), Inches(7.05)
            ph.width, ph.height = Inches(0.55), Inches(0.25)
            ph.text = ""
    if idx > 1:
        txt(s, BODY_L, 7.05, 4.2, 0.25, "Liang et al., CCS 2024",
            size=8.5, color=GRAY)
    txt(s, 11.95, 7.05, 0.55, 0.25, str(idx), size=9, color=GRAY,
        align=PP_ALIGN.RIGHT)
    return s


def set_placeholder(slide, idx, x, y, w, h, items, size=17, spacing=12):
    ph = slide.placeholders[idx]
    ph.left, ph.top = Inches(x), Inches(y)
    ph.width, ph.height = Inches(w), Inches(h)
    tf = ph.text_frame
    tf.clear()
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.space_after = Pt(spacing)
        p.line_spacing = 1.08
        for r in p.runs:
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.color.rgb = DARK
    return ph


def box(slide, x, y, w, h, fill=VERY_LIGHT, line=BLUE, line_width=1):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                 Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_width)
    return shp


def connector(slide, x1, y1, x2, y2, color=BLUE, width=1.5, arrow=False):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                   Inches(x2), Inches(y2))
    c.line.color.rgb = color
    c.line.width = Pt(width)
    if arrow:
        ln = c.line._get_or_add_ln()
        tail = OxmlElement("a:tailEnd")
        tail.set("type", "triangle")
        tail.set("w", "sm")
        tail.set("len", "sm")
        ln.append(tail)
    return c


def arrow(slide, x1, y1, x2, y2):
    return connector(slide, x1, y1, x2, y2, arrow=True)


def dotted(slide, x1, y1, x2, y2, color=GRID, width=1):
    c = connector(slide, x1, y1, x2, y2, color=color, width=width)
    ln = c.line._get_or_add_ln()
    dash = OxmlElement("a:prstDash")
    dash.set("val", "sysDot")
    ln.append(dash)
    return c


def txt(slide, x, y, w, h, value, size=16, bold=False, color=DARK,
        align=PP_ALIGN.LEFT, font=FONT, valign=MSO_ANCHOR.TOP, spacing=1.08):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = Inches(0)
    tf.margin_top = tf.margin_bottom = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = spacing
    r = p.add_run()
    r.text = value
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    return tb


def bullets(slide, x, y, w, h, items, size=16, gap=10, color=DARK):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0)
    tf.margin_top = tf.margin_bottom = Inches(0)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.line_spacing = 1.08
        p.space_after = Pt(gap)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(Inches(0.27)))
        pPr.set("indent", str(-Inches(0.21)))
        buFont = OxmlElement("a:buFont")
        buFont.set("typeface", FONT)
        pPr.append(buFont)
        buChar = OxmlElement("a:buChar")
        buChar.set("char", "•")
        pPr.append(buChar)
        for r in p.runs:
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.color.rgb = color
    return tb


def labeled_box(slide, x, y, w, h, label, sub=None, fill=LIGHT_BLUE):
    box(slide, x, y, w, h, fill=fill)
    txt(slide, x + 0.10, y + 0.12, w - 0.20, 0.28, label,
        size=12.5, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    if sub:
        txt(slide, x + 0.10, y + 0.42, w - 0.20, 0.26, sub,
            size=10.5, color=GRAY, align=PP_ALIGN.CENTER)


def notes(slide, value):
    slide.notes_slide.notes_text_frame.text = value


# ===========================================================================
# 1 — Титульный слайд
# ===========================================================================
s = add_slide(0, None, 1)
title = s.shapes.title
title.left, title.top = Inches(0.9), Inches(1.95)
title.width, title.height = Inches(11.5), Inches(1.75)
tf = title.text_frame
tf.clear()
p = tf.paragraphs[0]
r = p.add_run()
r.text = "Невидимый враг интернета:\nобнаружение и измерение отравления веб-кэша"
r.font.name = FONT
r.font.size = Pt(30)
r.font.bold = True
r.font.color.rgb = BLUE

sub = s.placeholders[1]
sub.left, sub.top = Inches(1.1), Inches(4.00)
sub.width, sub.height = Inches(10.8), Inches(1.45)
tf = sub.text_frame
tf.clear()
for i, line in enumerate([
    "Liang et al., ACM CCS 2024",
    "Метод: HCache  ·  Эксперимент: Tranco Top 1 000",
    "Докладчик: Комаров Александр Евгеньевич, 6114-100503D",
]):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    r = p.add_run()
    r.text = line
    r.font.name = FONT
    r.font.size = Pt(17 if i == 0 else 14)
    r.font.color.rgb = DARK if i == 0 else GRAY
notes(s, "Презентация по статье 2024 года. Рассматриваю один метод — HCache "
         "и один крупный эксперимент — сканирование доменов Tranco Top 1 000.")


# ===========================================================================
# 2 — План
# ===========================================================================
s = add_slide(1, "План доклада", 2)
road = [
    ("Проблема и пробел в исследованиях", "3–4"),
    ("Идея метода и HCache", "5–7"),
    ("Измерения и результаты", "8–10"),
    ("Ущерб, обсуждение и защита", "11"),
    ("Выводы", "12"),
]
y = 1.72
for label, pages in road:
    txt(s, 1.00, y, 8.15, 0.40, label, size=18, color=DARK)
    dotted(s, 9.35, y + 0.22, 11.35, y + 0.22)
    txt(s, 11.45, y, 0.80, 0.36, pages, size=13, bold=True,
        color=BLUE, align=PP_ALIGN.RIGHT)
    y += 0.92
notes(s, "Структура повторяет структуру статьи: проблема, метод, измерение, "
         "обсуждение и выводы.")


# ===========================================================================
# 3 — Проблема
# ===========================================================================
s = add_slide(5, "Один запрос атакующего — тысячи жертв", 3)
bullets(s, BODY_L, BODY_T, COL_W, 3.30, [
    "Ранние работы изучали WCP по отдельным случаям",
    "Угроза не была измерена в масштабе интернета",
    "Кэш общий на всех: 74% сайтов из топ-1000 используют CDN",
    "Один запрос ведёт к DoS, XSS или перенаправлению URL",
], size=16, gap=12)
box(s, BODY_L, 5.15, COL_W, 1.10, fill=VERY_LIGHT)
txt(s, BODY_L + 0.18, 5.36, COL_W - 0.36, 0.68,
    "Вопрос: насколько распространено явление и как измерять его безопасно?",
    size=14.5, bold=True, color=BLUE)

labeled_box(s, 6.95, 2.00, 1.35, 0.62, "Атакующий")
arrow(s, 8.32, 2.31, 8.53, 2.31)
labeled_box(s, 8.55, 1.91, 2.00, 0.80, "Общий кэш", "отравленная запись")
arrow(s, 9.55, 2.73, 9.55, 3.28)
for i, label in enumerate(["Пользователь 1", "Пользователь 2", "Пользователь 3"]):
    labeled_box(s, 7.125 + i * 1.70, 3.35, 1.45, 0.56, label)
txt(s, 6.95, 4.22, 5.20, 0.32, "Один ключ кэша — один отравленный ответ",
    size=12.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
notes(s, "Кэш переиспользует ответы. Если атакующий сохраняет вредоносный "
         "ответ под ключом, которым пользуется каждый, один запрос имеет "
         "много жертв: отказ в обслуживании, XSS или перенаправление.")


# ===========================================================================
# 4 — Модель угрозы
# ===========================================================================
s = add_slide(5, "Ключ кэша определяет, кто получит ответ", 4)
box(s, BODY_L, 1.60, COL_W, 3.45, fill=VERY_LIGHT)
txt(s, BODY_L + 0.18, 1.78, COL_W - 0.36, 0.24, "ПРИМЕР ЗАПРОСА",
    size=10.5, bold=True, color=BLUE)
for i, line in enumerate([
    "GET /1.css?x=1 HTTP/1.1",
    "Host: example.com",
    "User-Agent: Mozilla/5.0 Windows NT 10.0",
    "Accept: text/html,*/*",
    "Accept-Language: zh-CN,zh",
]):
    txt(s, BODY_L + 0.18, 2.16 + i * 0.40, COL_W - 0.36, 0.28,
        line, size=12, font="Consolas")
connector(s, BODY_L + 0.18, 4.28, BODY_L + COL_W - 0.18, 4.28,
          color=GRID, width=0.8)
txt(s, BODY_L + 0.18, 4.40, COL_W - 0.36, 0.30,
    "Ключ кэша: GET | example.com | /1.css?x=1",
    size=12, bold=True, color=BLUE, font="Consolas")

labeled_box(s, 6.95, 1.78, 2.45, 1.00, "В ключе кэша",
            "метод, хост, URI")
labeled_box(s, 10.05, 1.78, 2.45, 1.00, "Вне ключа кэша",
            "User-Agent, Accept и др.")
arrow(s, 9.42, 2.28, 10.02, 2.28)
txt(s, 7.55, 3.06, 4.45, 0.32, "Кэш и сервер расходятся", size=14,
    bold=True, color=BLUE, align=PP_ALIGN.CENTER)
arrow(s, 9.78, 3.46, 9.78, 3.82)
labeled_box(s, 7.05, 3.90, 5.45, 1.00, "Ошибка, редирект или скрипт в кэше",
            "повторяется для всех с тем же ключом")
box(s, BODY_L, 5.56, BODY_W, 0.78, fill=VERY_LIGHT)
txt(s, BODY_L + 0.18, 5.76, BODY_W - 0.36, 0.38,
    "Причина: заголовок вне ключа меняет ответ сервера",
    size=14.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
notes(s, "Ключ обычно содержит метод, хост и URI. Другие заголовки всё равно "
         "влияют на сервер. Когда кэш игнорирует заголовок, который использует "
         "источник, возникает расхождение — корень отравления кэша.")


# ===========================================================================
# 5 — Идея
# ===========================================================================
s = add_slide(5, "Идея: изменять то, что кэш игнорирует", 5)
cols = [
    ("Q1 · Генерация тестов", [
        "Стандартные HTTP-запросы по синтаксису RFC",
        "Перебор строки запроса, заголовков и тела",
        "Мутация полей, отсутствующих в ключе кэша",
    ]),
    ("Q2 · Обнаружение", [
        "Обычный запрос даёт базовый ответ",
        "Атакующий запрос сравнивается с ним",
        "Проверочный запрос подтверждает отравление",
    ]),
    ("Q3 · Безопасность", [
        "Случайный cache buster для каждого теста",
        "Каждый тест изолирован своим ключом кэша",
        "Обычные пользователи не затрагиваются",
    ]),
]
for i, (heading, items) in enumerate(cols):
    x = BODY_L + i * 4.06
    txt(s, x, 1.62, 3.52, 0.34, heading, size=15.5,
        bold=True, color=BLUE)
    bullets(s, x, 2.14, 3.52, 2.75, items, size=13.5, gap=12)
    if i < 2:
        connector(s, x + 3.76, 1.62, x + 3.76, 5.00,
                  color=GRID, width=0.8)
box(s, BODY_L, 5.42, BODY_W, 0.88, fill=VERY_LIGHT)
txt(s, BODY_L + 0.18, 5.64, BODY_W - 0.36, 0.44,
    "Главное: системный перебор с учётом ключа кэша вместо ручного поиска",
    size=14.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
notes(s, "Три вопроса: как порождать тесты, как обнаруживать отравление и как "
         "измерять безопасно. Ответы: мутация с учётом ключа кэша, трёхэтапное "
         "обнаружение и случайный cache buster.")


# ===========================================================================
# 6 — HCache
# ===========================================================================
s = add_slide(5, "HCache: три модуля единого конвейера", 6)
txt(s, BODY_L, 1.52, 5.4, 0.30, "Вход: домены Tranco Top 1 000",
    size=14, bold=True, color=BLUE)
mods = [
    ("A. Предварительная обработка", [
        "Расширение поддоменов",
        "Поиск целевых URL",
        "Дедупликация URL (SimHash)",
    ]),
    ("B. Генерация тестовых запросов", [
        "Создание стандартных HTTP-запросов",
        "Мутация строки, заголовков и тела",
        "Другие нестандартные запросы",
    ]),
    ("C. Обнаружение отравления кэша", [
        "Формирование проверочных запросов",
        "Анализ различий ответов",
        "Проверка отравления",
    ]),
]
for i, (heading, items) in enumerate(mods):
    x = BODY_L + i * 4.06
    box(s, x, 1.98, 3.52, 3.35, fill=VERY_LIGHT)
    txt(s, x + 0.16, 2.14, 3.20, 0.62, heading, size=14.5,
        bold=True, color=BLUE, spacing=1.02)
    bullets(s, x + 0.16, 2.90, 3.20, 2.10, items, size=13.5, gap=11)
    if i < 2:
        arrow(s, x + 3.54, 3.66, x + 4.04, 3.66)
txt(s, BODY_L, 5.62, BODY_W, 0.40,
    "Выход: очищенный список URL, мутированные запросы и подтверждённые случаи WCP",
    size=13.5, align=PP_ALIGN.CENTER)
notes(s, "HCache состоит из трёх модулей: подготовка данных, генерация "
         "тестов и обнаружение отравления. Каждый модуль соответствует "
         "отдельному этапу измерения.")


# ===========================================================================
# 7 — Обнаружение
# ===========================================================================
s = add_slide(5, "Обнаружение отравления за три запроса", 7)
steps = [
    ("1. Обычный запрос", "параметр A", "базовый ответ"),
    ("2. Атакующий запрос", "параметр B", "различия в ответе"),
    ("3. Проверочный запрос", "параметр B, в течение 1 с", "ключ кэша: HIT"),
]
for i, (heading, sub, result) in enumerate(steps):
    x = BODY_L + i * 4.06
    box(s, x, 1.62, 3.52, 1.72, fill=VERY_LIGHT)
    txt(s, x + 0.16, 1.80, 3.20, 0.32, heading, size=14.5,
        bold=True, color=BLUE)
    txt(s, x + 0.16, 2.26, 3.20, 0.30, sub, size=13)
    txt(s, x + 0.16, 2.72, 3.20, 0.30, result, size=13, color=BLUE)
    if i < 2:
        arrow(s, x + 3.54, 2.48, x + 4.04, 2.48)

txt(s, BODY_L, 3.78, COL_W, 0.32, "Анализ различий ответов",
    size=14.5, bold=True, color=BLUE)
bullets(s, BODY_L, 4.22, COL_W, 1.40, [
    "Изменился код статуса HTTP",
    "Изменилась длина тела ответа",
    "В ответе появился фрагмент атакующего запроса",
], size=14, gap=8)
txt(s, COL_R, 3.78, COL_W, 0.32, "Как убрать ложные срабатывания",
    size=14.5, bold=True, color=BLUE)
bullets(s, COL_R, 4.22, COL_W, 1.40, [
    "Повторный тест после задержки",
    "Проверка из других регионов",
    "Ручная верификация находки",
], size=14, gap=8)
box(s, BODY_L, 6.00, BODY_W, 0.60, fill=VERY_LIGHT)
txt(s, BODY_L + 0.16, 6.15, BODY_W - 0.32, 0.30,
    "Cache buster изолирует тестовый трафик от обычных пользователей",
    size=12.5, align=PP_ALIGN.CENTER)
notes(s, "Три запроса: обычный, атакующий и проверочный. Различия в статусе, "
         "длине и отражённом входе указывают на отравление. Повторный тест и "
         "проверка из других регионов убирают ложные срабатывания.")


# ===========================================================================
# 8 — Эксперимент
# ===========================================================================
s = add_slide(5, "От 1 000 доменов к рабочей выборке", 8)
rows = [
    ("Этап", "Значение", "Примечание"),
    ("Исходные домены", "1 000", "рейтинг Tranco"),
    ("Поддоменов найдено", "114 560", "рекурсивный обход"),
    ("Доступных сайтов HTTP(S)", "31 350", "только статус 200"),
    ("Ссылок до очистки", "4 427 590", "результат обхода"),
    ("URL после дедупликации", "1 417 004", "сходство SimHash"),
    ("Целей с кэшем", "22 114 доменов / 51 596 URL", "по заголовку cache identity"),
    ("Подтверждённых уязвимостей", "1 354 уязвимости / 1 556 URL", "с семи VPS-узлов"),
]
tbl_shape = s.shapes.add_table(len(rows), 3, Inches(BODY_L), Inches(1.62),
                               Inches(BODY_W), Inches(4.75))
table = tbl_shape.table
table.columns[0].width = Inches(3.70)
table.columns[1].width = Inches(4.70)
table.columns[2].width = Inches(3.23)
for r, row in enumerate(rows):
    for c, value in enumerate(row):
        cell = table.cell(r, c)
        cell.text = value
        cell.margin_left = Inches(0.10)
        cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.04)
        cell.margin_bottom = Inches(0.04)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in cell.text_frame.paragraphs:
            for run in p.runs:
                run.font.name = FONT
                run.font.size = Pt(11.5 if r else 12.5)
                run.font.bold = (r == 0 or r == len(rows) - 1)
                run.font.color.rgb = BLUE if (r == 0 or r == len(rows) - 1) else DARK
        if r == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = LIGHT_BLUE
box(s, BODY_L, 6.50, BODY_W, 0.38, fill=VERY_LIGHT, line=None)
txt(s, BODY_L + 0.14, 6.57, BODY_W - 0.28, 0.24,
    "Измерения повторялись из разных точек и проходили перекрёстную проверку",
    size=11.5, color=GRAY, align=PP_ALIGN.CENTER)
notes(s, "Авторы обходят 114 560 поддоменов, оставляют 31 350 живых сайтов, "
         "собирают более 4,4 млн ссылок, дедуплицируют их и сканируют 51 596 "
         "URL с кэшем из семи удалённых узлов.")


# ===========================================================================
# 9 — Результаты
# ===========================================================================
s = add_slide(5, "Угроза масштабна — и отчасти нова", 9)
txt(s, BODY_L, 1.46, BODY_W, 0.34,
    "1 354 находки  ·  172 домена  ·  17% доменов  ·  14 типов атак, 7 новых",
    size=14.5, bold=True, color=BLUE)
data = CategoryChartData()
data.categories = [
    "Превышение размера заголовка", "Внутренний маршрут", "Переопределение метода",
    "Заголовок Identify", "Заголовок Forwarded", "Параметр HTTP",
    "Заголовок If", "Fat GET",
]
data.add_series("Затронутые сайты", (269, 237, 149, 118, 96, 84, 79, 67))
gframe = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(BODY_L),
                            Inches(1.92), Inches(7.35), Inches(4.75), data)
chart = gframe.chart
chart.has_legend = False
chart.has_title = False
plot = chart.plots[0]
plot.gap_width = 45
plot.has_data_labels = True
plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
plot.data_labels.font.size = Pt(10)
plot.data_labels.font.color.rgb = DARK
series = plot.series[0]
series.format.fill.solid()
series.format.fill.fore_color.rgb = BLUE
series.format.line.fill.background()
cat_axis = chart.category_axis
cat_axis.tick_labels.font.size = Pt(9.5)
cat_axis.has_major_gridlines = False
val_axis = chart.value_axis
val_axis.tick_labels.font.size = Pt(10)
val_axis.has_major_gridlines = True
val_axis.major_gridlines.format.line.color.rgb = GRID
val_axis.has_title = True
val_axis.axis_title.text_frame.text = "Число затронутых сайтов"
for p in val_axis.axis_title.text_frame.paragraphs:
    for r in p.runs:
        r.font.name = FONT
        r.font.size = Pt(10)
        r.font.color.rgb = GRAY

txt(s, 8.45, 1.92, 4.05, 0.30, "Как читать график", size=13.5,
    bold=True, color=BLUE)
bullets(s, 8.45, 2.38, 4.05, 3.60, [
    "Известные векторы дают более половины находок",
    "Выявлено семь новых семейств заголовков",
    "Превышение размера заголовка — крупнейший вектор",
    "Защита одного заголовка недостаточна",
], size=13.5, gap=14)
notes(s, "Сканирование нашло 1 354 уязвимости. Обнаружено 14 типов атак, "
         "семь из которых новые. Известные атаки всё ещё дают больше "
         "половины находок — значит, они остаются неисправленными.")


# ===========================================================================
# 10 — Ранг и протокол
# ===========================================================================
s = add_slide(5, "Ни ранг, ни версия HTTP не защищают", 10)
txt(s, BODY_L, 1.58, COL_W, 0.32, "Ранг Tranco", size=14.5,
    bold=True, color=BLUE)
txt(s, BODY_L, 2.02, COL_W, 0.62,
    "Уязвимые сайты распределены по рейтингу довольно равномерно",
    size=14.5)
connector(s, BODY_L + 0.30, 3.18, BODY_L + 5.25, 3.18, color=GRID, width=1)
for i in range(12):
    px = BODY_L + 0.30 + i * (4.95 / 11)
    dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - 0.045),
                             Inches(3.135), Inches(0.09), Inches(0.09))
    dot.fill.solid()
    dot.fill.fore_color.rgb = BLUE
    dot.line.fill.background()
txt(s, BODY_L + 0.15, 3.36, 1.0, 0.22, "ранг 1", size=10, color=GRAY)
txt(s, BODY_L + 4.32, 3.36, 1.1, 0.22, "ранг 1 000", size=10, color=GRAY)
bullets(s, BODY_L, 3.86, COL_W, 1.55, [
    "Нет заметной концентрации у популярных доменов",
    "Популярность не является признаком риска",
], size=14, gap=10)

txt(s, COL_R, 1.58, COL_W, 0.32, "HTTP/1.1 и HTTP/2",
    size=14.5, bold=True, color=BLUE)
txt(s, COL_R, 2.02, COL_W, 0.62,
    "Все находки для HTTP/1.1 работали и по HTTP/2", size=14.5)
labeled_box(s, COL_R, 3.00, 1.75, 0.58, "HTTP/1.1")
arrow(s, COL_R + 1.78, 3.29, COL_R + 3.28, 3.29)
txt(s, COL_R + 2.20, 2.92, 0.65, 0.24, "HIT", size=10,
    bold=True, color=BLUE, align=PP_ALIGN.CENTER)
labeled_box(s, COL_R + 3.30, 3.00, 1.75, 0.58, "HTTP/2")
txt(s, COL_R, 3.80, COL_W, 0.32,
    "Около 90% сайтов делят кэш между версиями протокола",
    size=13.5, bold=True, color=BLUE)
bullets(s, COL_R, 4.26, COL_W, 1.20, [
    "Отравление переходит между версиями протокола",
    "Запрос по HTTP/1.1 влияет на пользователя HTTP/2",
], size=13.5, gap=9)
box(s, BODY_L, 6.02, BODY_W, 0.66, fill=VERY_LIGHT)
txt(s, BODY_L + 0.16, 6.20, BODY_W - 0.32, 0.30,
    "Вопрос к аудитории: убирает ли переход на HTTP/2 этот риск?",
    size=13.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
notes(s, "Распределение по рангу равномерное. Все находки работали и по "
         "HTTP/2. Около 90% сайтов делят кэш между версиями, поэтому атака "
         "через одну версию достигает пользователей другой.")


# ===========================================================================
# 11 — Ущерб и защита
# ===========================================================================
s = add_slide(3, "От ошибки в кэше к реальному ущербу", 11)
set_placeholder(s, 1, BODY_L, 1.55, COL_W, 5.15, [
    "Отказ в обслуживании из-за кэшированных ошибок 4xx и 5xx",
    "Межсайтовый скриптинг через нефильтруемые параметры",
    "Произвольное перенаправление URL через заголовки Forwarded",
], size=15.5, spacing=15)
set_placeholder(s, 2, COL_R, 1.55, COL_W, 5.15, [
    "Включить рискованные заголовки в ключ кэша",
    "Соблюдать правила RFC для кэшируемых статусов",
    "Улучшить обработку исключений на сервере",
    "Не кэшировать динамически создаваемые страницы",
    "Сократить время кэширования ошибок",
], size=15, spacing=11)
txt(s, BODY_L, 1.34, COL_W, 0.26, "Ущерб", size=13.5,
    bold=True, color=BLUE)
txt(s, COL_R, 1.34, COL_W, 0.26, "Защита", size=13.5,
    bold=True, color=BLUE)
box(s, BODY_L, 6.25, BODY_W, 0.50, fill=VERY_LIGHT, line=None)
txt(s, BODY_L + 0.16, 6.36, BODY_W - 0.32, 0.26,
    "Ответственное раскрытие: 15+ благодарностей и более $1000 вознаграждений",
    size=12.5, align=PP_ALIGN.CENTER)
notes(s, "Кэшированные ошибки ведут к отказу в обслуживании, отражённые "
         "параметры — к XSS, заголовки Forwarded — к перенаправлению. Защита: "
         "богатый ключ кэша, корректное кэширование, безопасная обработка "
         "ошибок и короткий TTL для ошибок.")


# ===========================================================================
# 12 — Выводы
# ===========================================================================
s = add_slide(1, "Главные выводы", 12)
set_placeholder(s, 1, BODY_L, 1.55, BODY_W, 3.60, [
    "Первая системная оценка отравления веб-кэша в масштабе интернета",
    "1 354 находки на 172 доменах — 17% обследованных доменов",
    "WCP сохраняется и в новых протоколах, включая HTTP/2",
    "Ответственное раскрытие дало исправления и вознаграждения",
], size=16.5, spacing=13)
box(s, BODY_L, 5.05, BODY_W, 1.05, fill=LIGHT_BLUE, line=None)
txt(s, BODY_L + 0.20, 5.20, BODY_W - 0.40, 0.26,
    "Вопрос аудитории", size=11, bold=True, color=BLUE)
txt(s, BODY_L + 0.20, 5.52, BODY_W - 0.40, 0.38,
    "Должен ли кэш хранить только то, что явно входит в его ключ?",
    size=15.5, bold=True, color=DARK)
txt(s, BODY_L, 6.35, 8.0, 0.28, "Спасибо за внимание — жду вопросов",
    size=13, bold=True, color=BLUE)
notes(s, "Отравление кэша возникает из-за расхождения между кэшем и "
         "источником. Системное сканирование показывает проблему в масштабе. "
         "Ни популярность, ни HTTP/2 не убирают риск. Спасибо за внимание.")


prs.save(OUT)
print("saved", OUT, "slides:", len(prs.slides._sldIdLst))
