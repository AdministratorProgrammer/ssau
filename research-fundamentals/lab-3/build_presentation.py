#!/usr/bin/env python3
"""Build the lab-3 presentation with plain built-in PowerPoint styling.

The deck uses the standard PowerPoint title/content/two-content layouts,
theme colours and ordinary shapes. No custom captions, no animation.
Source: Liang et al., ACM CCS 2024.
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.chart.data import CategoryChartData
from pptx.oxml.xmlchemy import OxmlElement

OUT = "WCP_HCache_presentation_v1.pptx"

# Standard Office theme palette
BLUE = RGBColor(0x44, 0x72, 0xC4)
LIGHT_BLUE = RGBColor(0xD9, 0xE2, 0xF3)
VERY_LIGHT = RGBColor(0xF2, 0xF6, 0xFC)
DARK = RGBColor(0x26, 0x26, 0x26)
GRAY = RGBColor(0x59, 0x59, 0x59)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GRID = RGBColor(0xD9, 0xD9, 0xD9)

FONT = "Calibri"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

TITLE_L = 0.75
TITLE_T = 0.42
TITLE_W = 11.83
BODY_L = 0.85
BODY_T = 1.55
BODY_W = 11.63
BODY_H = 5.20
COL_W = 5.55
COL_R = 6.95


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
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


def set_placeholder(slide, idx, x, y, w, h, items, size=18, spacing=10):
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


def txt(slide, x, y, w, h, value, size=17, bold=False, color=DARK,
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


def bullets(slide, x, y, w, h, items, size=17, gap=10, color=DARK):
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
        size=13, bold=True, color=DARK, align=PP_ALIGN.CENTER)
    if sub:
        txt(slide, x + 0.10, y + 0.42, w - 0.20, 0.26, sub,
            size=11, color=GRAY, align=PP_ALIGN.CENTER)


def notes(slide, value):
    slide.notes_slide.notes_text_frame.text = value


# ===========================================================================
# 1 — Title slide
# ===========================================================================
s = add_slide(0, None, 1)
title = s.shapes.title
title.left, title.top = Inches(0.9), Inches(2.05)
title.width, title.height = Inches(11.5), Inches(1.55)
tf = title.text_frame
tf.clear()
p = tf.paragraphs[0]
r = p.add_run()
r.text = "Internet’s Invisible Enemy:\nDetecting and Measuring Web Cache Poisoning"
r.font.name = FONT
r.font.size = Pt(32)
r.font.bold = True
r.font.color.rgb = BLUE

sub = s.placeholders[1]
sub.left, sub.top = Inches(1.1), Inches(3.90)
sub.width, sub.height = Inches(10.8), Inches(1.35)
tf = sub.text_frame
tf.clear()
for i, line in enumerate([
    "Liang et al., ACM CCS 2024",
    "Method: HCache · Experiment: Tranco Top 1,000",
    "Presenter: Комаров Александр Евгеньевич, 6114-100503D",
]):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    r = p.add_run()
    r.text = line
    r.font.name = FONT
    r.font.size = Pt(18 if i == 0 else 15)
    r.font.color.rgb = DARK if i == 0 else GRAY
notes(s, "This presentation describes the HCache study published at ACM CCS "
         "2024. I will cover one method and one large-scale experiment.")


# ===========================================================================
# 2 — Roadmap (Title and Content)
# ===========================================================================
s = add_slide(1, "Roadmap", 2)
road = [
    ("Introduction: problem and research gap", "3–4"),
    ("Methodology: core idea and HCache", "5–7"),
    ("Measurement study and findings", "8–10"),
    ("Threat analysis, discussion and mitigation", "11"),
    ("Conclusion", "12"),
]
y = 1.72
for label, pages in road:
    txt(s, 1.00, y, 8.15, 0.40, label, size=18, color=DARK)
    dotted(s, 9.35, y + 0.22, 11.35, y + 0.22)
    txt(s, 11.45, y, 0.80, 0.36, pages, size=13, bold=True,
        color=BLUE, align=PP_ALIGN.RIGHT)
    y += 0.92
notes(s, "The talk follows the structure of the paper: problem, method, "
         "measurement, discussion and conclusion.")


# ===========================================================================
# 3 — Problem (Title Only + simple shapes)
# ===========================================================================
s = add_slide(5, "One attacker request, thousands of victims", 3)
bullets(s, BODY_L, BODY_T, COL_W, 3.30, [
    "Earlier work studied WCP case by case",
    "The threat landscape was not measured at scale",
    "Caches are shared: 74% of top-1k sites use CDNs",
    "One request can yield DoS, XSS or arbitrary redirection",
], size=17, gap=12)
box(s, BODY_L, 5.15, COL_W, 1.10, fill=VERY_LIGHT)
txt(s, BODY_L + 0.18, 5.36, COL_W - 0.36, 0.68,
    "Question: how widespread is WCP, and how can it be measured safely?",
    size=15.5, bold=True, color=BLUE)

labeled_box(s, 6.95, 2.00, 1.35, 0.62, "Attacker")
arrow(s, 8.32, 2.31, 8.53, 2.31)
labeled_box(s, 8.55, 1.91, 2.00, 0.80, "Shared cache", "poisoned entry")
arrow(s, 9.55, 2.73, 9.55, 3.28)
for i, label in enumerate(["User 1", "User 2", "User 3"]):
    labeled_box(s, 7.125 + i * 1.70, 3.35, 1.45, 0.56, label)
txt(s, 6.95, 4.22, 5.20, 0.32, "Same cache key, same poisoned answer",
    size=13.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
notes(s, "Caches reuse responses. If an attacker stores a harmful response "
         "under a key that ordinary users share, one request has many victims.")


# ===========================================================================
# 4 — Threat model
# ===========================================================================
s = add_slide(5, "The cache key decides who shares an answer", 4)
box(s, BODY_L, 1.60, COL_W, 3.45, fill=VERY_LIGHT)
txt(s, BODY_L + 0.18, 1.78, COL_W - 0.36, 0.24, "EXAMPLE REQUEST",
    size=10.5, bold=True, color=BLUE)
for i, line in enumerate([
    "GET /1.css?x=1 HTTP/1.1",
    "Host: example.com",
    "User-Agent: Mozilla/5.0 Windows NT 10.0",
    "Accept: text/html,*/*",
    "Accept-Language: zh-CN,zh",
]):
    txt(s, BODY_L + 0.18, 2.16 + i * 0.40, COL_W - 0.36, 0.28,
        line, size=12.5, font="Consolas")
connector(s, BODY_L + 0.18, 4.28, BODY_L + COL_W - 0.18, 4.28,
          color=GRID, width=0.8)
txt(s, BODY_L + 0.18, 4.40, COL_W - 0.36, 0.30,
    "Cache key: GET | example.com | /1.css?x=1",
    size=12.5, bold=True, color=BLUE, font="Consolas")

labeled_box(s, 6.95, 1.78, 2.45, 1.00, "In the cache key",
            "method, host, URI")
labeled_box(s, 10.05, 1.78, 2.45, 1.00, "Outside the cache key",
            "User-Agent, Accept, etc.")
arrow(s, 9.42, 2.28, 10.02, 2.28)
txt(s, 7.55, 3.06, 4.45, 0.32, "Parsing mismatch", size=15,
    bold=True, color=BLUE, align=PP_ALIGN.CENTER)
arrow(s, 9.78, 3.46, 9.78, 3.82)
labeled_box(s, 7.05, 3.90, 5.45, 1.00, "Cached error, redirect or script",
            "replayed to victims with the same key")
box(s, BODY_L, 5.56, BODY_W, 0.78, fill=VERY_LIGHT)
txt(s, BODY_L + 0.18, 5.76, BODY_W - 0.36, 0.38,
    "Root cause: a field outside the key changes the origin response",
    size=15.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
notes(s, "The key usually contains method, host and URI. Other headers still "
         "affect the origin. When the cache ignores a header the origin uses, "
         "the two systems disagree about the same request.")


# ===========================================================================
# 5 — Core idea
# ===========================================================================
s = add_slide(5, "Core idea: mutate what the cache ignores", 5)
cols = [
    ("Q1 · Test generation", [
        "Standard HTTP requests from RFC syntax",
        "Enumerate request line, headers and body",
        "Mutate fields absent from cache keys",
    ]),
    ("Q2 · Detection", [
        "Normal request gives the baseline",
        "Attack request is compared with it",
        "Validation request confirms poisoning",
    ]),
    ("Q3 · Safe measurement", [
        "Random cache buster for every test",
        "Test traffic stays in its own cache entry",
        "Ordinary users are not affected",
    ]),
]
for i, (heading, items) in enumerate(cols):
    x = BODY_L + i * 4.06
    txt(s, x, 1.62, 3.52, 0.34, heading, size=16.5,
        bold=True, color=BLUE)
    bullets(s, x, 2.14, 3.52, 2.75, items, size=15, gap=12)
    if i < 2:
        connector(s, x + 3.76, 1.62, x + 3.76, 5.00,
                  color=GRID, width=0.8)
box(s, BODY_L, 5.42, BODY_W, 0.88, fill=VERY_LIGHT)
txt(s, BODY_L + 0.18, 5.64, BODY_W - 0.36, 0.44,
    "Claim: a cache-key-aware, systematic pipeline replaces manual exploit discovery",
    size=15.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
notes(s, "The paper asks how to generate tests, how to detect poisoning and "
         "how to measure safely. The answers are cache-key-aware mutation, "
         "three-phase detection and a random cache buster.")


# ===========================================================================
# 6 — HCache workflow
# ===========================================================================
s = add_slide(5, "HCache: three modules, one pipeline", 6)
txt(s, BODY_L, 1.52, 5.4, 0.30, "Input: Tranco Top 1,000 domains",
    size=14.5, bold=True, color=BLUE)
mods = [
    ("A. Preprocessing Module", [
        "Subdomain Extension",
        "Target URL Finding",
        "URL Deduplication (SimHash)",
    ]),
    ("B. Test-case Generation Module", [
        "Standard HTTP Request Creation",
        "Request Line / Headers / Body Mutation",
        "Other Illegal Request Mutation",
    ]),
    ("C. Cache-poisoning Detection Module", [
        "Detecting Request Generation",
        "Response Difference Analysis",
        "Poisoning Validation",
    ]),
]
for i, (heading, items) in enumerate(mods):
    x = BODY_L + i * 4.06
    box(s, x, 1.98, 3.52, 3.35, fill=VERY_LIGHT)
    txt(s, x + 0.16, 2.14, 3.20, 0.62, heading, size=15.5,
        bold=True, color=BLUE, spacing=1.02)
    bullets(s, x + 0.16, 2.90, 3.20, 2.10, items, size=14.5, gap=11)
    if i < 2:
        arrow(s, x + 3.54, 3.66, x + 4.04, 3.66)
txt(s, BODY_L, 5.62, BODY_W, 0.40,
    "Output: compact URL list, mutated requests and confirmed WCP cases",
    size=15, align=PP_ALIGN.CENTER)
notes(s, "HCache has three modules: preprocessing, test-case generation and "
         "cache-poisoning detection. Each module corresponds to one stage of "
         "the measurement pipeline.")


# ===========================================================================
# 7 — Detection
# ===========================================================================
s = add_slide(5, "Detect a poisoning in three requests", 7)
steps = [
    ("1. Normal request", "parameter A", "baseline response"),
    ("2. Attack request", "parameter B", "response difference"),
    ("3. Validation request", "parameter B, within 1 s", "cache identity: HIT"),
]
for i, (heading, sub, result) in enumerate(steps):
    x = BODY_L + i * 4.06
    box(s, x, 1.62, 3.52, 1.72, fill=VERY_LIGHT)
    txt(s, x + 0.16, 1.80, 3.20, 0.32, heading, size=15.5,
        bold=True, color=BLUE)
    txt(s, x + 0.16, 2.26, 3.20, 0.30, sub, size=14)
    txt(s, x + 0.16, 2.72, 3.20, 0.30, result, size=14, color=BLUE)
    if i < 2:
        arrow(s, x + 3.54, 2.48, x + 4.04, 2.48)
txt(s, BODY_L, 3.78, COL_W, 0.32, "Response Difference Analysis",
    size=15.5, bold=True, color=BLUE)
bullets(s, BODY_L, 4.22, COL_W, 1.40, [
    "HTTP status code changed",
    "Response body length changed",
    "Payload from the attack request reflected",
], size=15, gap=8)
txt(s, COL_R, 3.78, COL_W, 0.32, "False-positive control",
    size=15.5, bold=True, color=BLUE)
bullets(s, COL_R, 4.22, COL_W, 1.40, [
    "Retest the case after a delay",
    "Cross-check from different regions",
    "Verify the finding manually",
], size=15, gap=8)
box(s, BODY_L, 6.00, BODY_W, 0.60, fill=VERY_LIGHT)
txt(s, BODY_L + 0.16, 6.15, BODY_W - 0.32, 0.30,
    "The cache buster keeps all test traffic isolated from normal users",
    size=13.5, align=PP_ALIGN.CENTER)
notes(s, "Three requests are used: normal, attack and validation. Differences "
         "in status, length and reflected content reveal poisoning. The "
         "authors retest and cross-check to remove false positives.")


# ===========================================================================
# 8 — Experiment setup (native PowerPoint table)
# ===========================================================================
s = add_slide(5, "From 1,000 seeds to a measurable sample", 8)
rows = [
    ("Stage", "Value", "Note"),
    ("Seed domains", "1,000", "Tranco ranking"),
    ("Subdomains extracted", "114,560", "recursive crawl"),
    ("Surviving HTTP(S) sites", "31,350", "status 200 only"),
    ("Raw URL links", "4,427,590", "crawler output"),
    ("URLs after deduplication", "1,417,004", "SimHash similarity"),
    ("Cache-bearing targets", "22,114 domains / 51,596 URLs", "cache identity header"),
    ("Confirmed findings", "1,354 vulnerabilities / 1,556 URLs", "seven VPS locations"),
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
                run.font.size = Pt(12.5 if r else 13)
                run.font.bold = (r == 0 or r == len(rows) - 1)
                run.font.color.rgb = BLUE if (r == 0 or r == len(rows) - 1) else DARK
        if r == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = LIGHT_BLUE
box(s, BODY_L, 6.50, BODY_W, 0.38, fill=VERY_LIGHT, line=None)
txt(s, BODY_L + 0.14, 6.57, BODY_W - 0.28, 0.24,
    "Measurements repeated across locations and cross-validated",
    size=12, color=GRAY, align=PP_ALIGN.CENTER)
notes(s, "The authors crawl 114,560 subdomains, keep 31,350 alive sites, "
         "collect over 4.4 million URLs, deduplicate them and scan 51,596 "
         "cache-bearing URLs from seven VPS locations.")


# ===========================================================================
# 9 — Results (native PowerPoint chart)
# ===========================================================================
s = add_slide(5, "The threat is large — and partly new", 9)
txt(s, BODY_L, 1.46, BODY_W, 0.34,
    "1,354 findings   ·   172 domains   ·   17% of domains   ·   14 attack types, 7 new",
    size=15.5, bold=True, color=BLUE)
data = CategoryChartData()
data.categories = [
    "HTTP Header Oversize", "Internal Route Header", "HTTP Method Override",
    "Identify Header", "Forwarded Header", "HTTP Parameter",
    "If Request", "Fat GET",
]
data.add_series("Affected websites", (269, 237, 149, 118, 96, 84, 79, 67))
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
cat_axis.tick_labels.font.size = Pt(10)
cat_axis.has_major_gridlines = False
val_axis = chart.value_axis
val_axis.tick_labels.font.size = Pt(10)
val_axis.has_major_gridlines = True
val_axis.major_gridlines.format.line.color.rgb = GRID
val_axis.has_title = True
val_axis.axis_title.text_frame.text = "Number of affected websites"
for p in val_axis.axis_title.text_frame.paragraphs:
    for r in p.runs:
        r.font.name = FONT
        r.font.size = Pt(10)
        r.font.color.rgb = GRAY

txt(s, 8.45, 1.92, 4.05, 0.30, "Reading the chart", size=14,
    bold=True, color=BLUE)
bullets(s, 8.45, 2.38, 4.05, 3.60, [
    "Known vectors still cause over half of findings",
    "Seven new HTTP header families were identified",
    "Oversized headers are the largest single vector",
    "Protecting one header is not sufficient",
], size=14, gap=14)
notes(s, "The scan found 1,354 vulnerabilities. Fourteen attack types appear "
         "and seven are new. Known attacks still account for more than half "
         "of all findings.")


# ===========================================================================
# 10 — Rank and protocol
# ===========================================================================
s = add_slide(5, "Neither rank nor HTTP version protects you", 10)
txt(s, BODY_L, 1.58, COL_W, 0.32, "Tranco rank", size=15.5,
    bold=True, color=BLUE)
txt(s, BODY_L, 2.02, COL_W, 0.62,
    "Vulnerable sites are fairly uniformly distributed across the ranking",
    size=15.5)
connector(s, BODY_L + 0.30, 3.18, BODY_L + 5.25, 3.18, color=GRID, width=1)
for i in range(12):
    px = BODY_L + 0.30 + i * (4.95 / 11)
    dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - 0.045),
                             Inches(3.135), Inches(0.09), Inches(0.09))
    dot.fill.solid()
    dot.fill.fore_color.rgb = BLUE
    dot.line.fill.background()
txt(s, BODY_L + 0.15, 3.36, 1.0, 0.22, "rank 1", size=10, color=GRAY)
txt(s, BODY_L + 4.32, 3.36, 1.1, 0.22, "rank 1,000", size=10, color=GRAY)
bullets(s, BODY_L, 3.86, COL_W, 1.55, [
    "No strong concentration among popular domains",
    "Popularity is not a useful risk signal",
], size=15, gap=10)

txt(s, COL_R, 1.58, COL_W, 0.32, "HTTP/1.1 and HTTP/2",
    size=15.5, bold=True, color=BLUE)
txt(s, COL_R, 2.02, COL_W, 0.62,
    "All HTTP/1.1 findings also existed over HTTP/2", size=15.5)
labeled_box(s, COL_R, 3.00, 1.75, 0.58, "HTTP/1.1")
arrow(s, COL_R + 1.78, 3.29, COL_R + 3.28, 3.29)
txt(s, COL_R + 2.20, 2.92, 0.65, 0.24, "HIT", size=10,
    bold=True, color=BLUE, align=PP_ALIGN.CENTER)
labeled_box(s, COL_R + 3.30, 3.00, 1.75, 0.58, "HTTP/2")
txt(s, COL_R, 3.80, COL_W, 0.32,
    "About 90% of sites share caches across versions",
    size=14.5, bold=True, color=BLUE)
bullets(s, COL_R, 4.26, COL_W, 1.20, [
    "Poisoning crosses protocol versions in both directions",
    "An HTTP/1.1 request can affect an HTTP/2 user",
], size=14.5, gap=9)
box(s, BODY_L, 6.02, BODY_W, 0.66, fill=VERY_LIGHT)
txt(s, BODY_L + 0.16, 6.20, BODY_W - 0.32, 0.30,
    "Discussion question: does upgrading to HTTP/2 remove the risk?",
    size=14.5, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
notes(s, "The distribution across ranks is fairly uniform. All findings also "
         "worked over HTTP/2, and about 90 percent of sites share caches "
         "between versions.")


# ===========================================================================
# 11 — Impact and mitigation (Two Content layout)
# ===========================================================================
s = add_slide(3, "From cached error to real damage", 11)
set_placeholder(s, 1, BODY_L, 1.55, COL_W, 5.15, [
    "Denial of service through cached 4xx and 5xx errors",
    "Cross-site scripting from unfiltered parameters",
    "Arbitrary URL redirection via forwarded headers",
], size=17, spacing=16)
set_placeholder(s, 2, COL_R, 1.55, COL_W, 5.15, [
    "Add risky headers to the cache key",
    "Follow RFC rules for cacheable status codes",
    "Improve exception handling at the web server",
    "Disable caching of dynamically generated content",
    "Reduce the caching time of error pages",
], size=16, spacing=12)
txt(s, BODY_L, 1.34, COL_W, 0.26, "Attack impact", size=14,
    bold=True, color=BLUE)
txt(s, COL_R, 1.34, COL_W, 0.26, "Mitigation", size=14,
    bold=True, color=BLUE)
box(s, BODY_L, 6.25, BODY_W, 0.50, fill=VERY_LIGHT, line=None)
txt(s, BODY_L + 0.16, 6.36, BODY_W - 0.32, 0.26,
    "Responsible disclosure: 15+ acknowledgements and over $1,000 in bounties",
    size=13, align=PP_ALIGN.CENTER)
notes(s, "Cached errors cause denial of service, reflected parameters cause "
         "XSS, and forwarded headers can redirect users. Mitigations include "
         "richer cache keys, RFC-compliant caching and safer error handling.")


# ===========================================================================
# 12 — Conclusion (Title and Content)
# ===========================================================================
s = add_slide(1, "Key takeaways", 12)
set_placeholder(s, 1, BODY_L, 1.55, BODY_W, 3.60, [
    "First systematic, large-scale evaluation of web cache poisoning",
    "1,354 findings across 172 domains, 17% of the measured domains",
    "WCP also persists in newer protocol deployments, including HTTP/2",
    "Responsible disclosure produced fixes, acknowledgements and bounties",
], size=18, spacing=14)
box(s, BODY_L, 5.05, BODY_W, 1.05, fill=LIGHT_BLUE, line=None)
txt(s, BODY_L + 0.20, 5.20, BODY_W - 0.40, 0.26,
    "Question for the audience", size=11.5, bold=True, color=BLUE)
txt(s, BODY_L + 0.20, 5.52, BODY_W - 0.40, 0.38,
    "Should caches store only what is explicitly included in the key?",
    size=16.5, bold=True, color=DARK)
txt(s, BODY_L, 6.35, 8.0, 0.28, "Thank you — questions welcome",
    size=14, bold=True, color=BLUE)
notes(s, "Cache poisoning comes from a disagreement between cache and origin. "
         "Systematic scanning reveals it at scale, and neither popularity nor "
         "HTTP version removes the exposure. Thank you.")


prs.save(OUT)
print("saved", OUT, "slides:", len(prs.slides._sldIdLst))
