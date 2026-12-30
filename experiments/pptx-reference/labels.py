"""Paired point-label controls. Only one attribute changes inside each chart family."""

from lxml import etree as xml
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_MARK
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
NAVY, BLUE, TEAL, GOLD = "122F49", "305B82", "00786E", "925921"
FLAGS = (
    ("showVal", "Reported value", "Hide the peak label"),
    ("sourceLinked", "Workbook number format", "Use the whole-number format"),
    ("showCatName", "Fiscal year", "Omit the year from the label"),
    ("showSerName", "Series name", "Omit the metric name"),
    ("showPercent", "Share of revenue", "Hide the largest share label"),
)
VARIANTS = (("1", "Numeric"), ("true", "Boolean"), (None, "Default"), ("false", "Off"))


def region(i):
    x, y = 34 + 456 * (i % 2), 108 + 199 * (i // 2)
    return x, y, x + 436, y + 160


def text(slide, name, x, y, width, height, value, size, color=NAVY, bold=False, right=False, fill=None):
    box = slide.shapes.add_textbox(*map(Pt, (x, y, width, height)))
    box.name = name
    if fill:
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string(fill)
    frame = box.text_frame
    frame.auto_size = None
    frame.word_wrap = False
    frame.margin_left = frame.margin_right = Pt(7 if fill else 0)
    frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    line = frame.paragraphs[0]
    line.alignment = PP_ALIGN.RIGHT if right else PP_ALIGN.LEFT
    line.space_before = line.space_after = Pt(0)
    line.text = value
    font = line.font
    font.name, font.size, font.bold = "Arial", Pt(size), bold
    font.color.rgb = RGBColor.from_string(color)


def point_labels(series, flag, spelling):
    ring = flag == "showPercent"
    labels = xml.Element(C + "dLbls")
    point = xml.SubElement(labels, C + "dLbl")
    xml.SubElement(point, C + "idx", val="2")
    if flag == "sourceLinked":
        num = xml.SubElement(point, C + "numFmt", formatCode="0")
        if spelling is not None:
            num.set("sourceLinked", spelling)
    style = xml.SubElement(labels, C + "txPr")
    xml.SubElement(style, A + "bodyPr")
    xml.SubElement(style, A + "lstStyle")
    para = xml.SubElement(xml.SubElement(style, A + "p"), A + "pPr")
    run = xml.SubElement(para, A + "defRPr", sz="1100", b="1")
    xml.SubElement(xml.SubElement(run, A + "solidFill"), A + "srgbClr", val="FFFFFF" if ring else NAVY)
    xml.SubElement(run, A + "latin", typeface="Arial")
    for node in (point, labels):
        if not ring:
            xml.SubElement(node, C + "dLblPos", val="outEnd")
        for name in (
            "showLegendKey",
            "showVal",
            "showCatName",
            "showSerName",
            "showPercent",
            "showBubbleSize",
        ):
            enabled = name == ("showPercent" if ring else "showVal")
            value = spelling if node is point and name == flag else str(int(enabled))
            setting = xml.SubElement(node, C + name)
            if value is not None:
                setting.set("val", value)
    series.find(C + "cat").addprevious(labels)


def plot(slide, flag, i):
    spelling, variant = VARIANTS[i]
    x, y, right, bottom = region(i)
    pos = tuple(map(Pt, (x, y, right - x, bottom - y)))
    ring = flag == "showPercent"
    data = CategoryChartData()
    if ring:
        data.categories = ("Licensing", "Support", "Subscriptions")
        data.add_series("Revenue", [115, 165, 220])
        kind = XL_CHART_TYPE.DOUGHNUT
    else:
        data.categories = ("FY25A", "FY26A", "FY27E", "FY28E", "FY29E")
        data.add_series("Margin", [0.31, 0.36, 0.42, 0.37, 0.41], number_format="0%")
        kind = XL_CHART_TYPE.COLUMN_CLUSTERED
    frame = slide.shapes.add_chart(kind, *pos, data)
    frame.name = f"{flag} / {variant}"
    chart = frame.chart
    chart.font.name, chart.font.size = "Arial", Pt(10)
    chart.font.color.rgb = RGBColor.from_string(NAVY)
    chart.has_legend = ring
    tree = chart._chartSpace
    tree.xpath(".//c:autoTitleDeleted")[0].set("val", "1")
    if ring:
        chart.legend.position = XL_LEGEND_POSITION.RIGHT
        chart.legend.include_in_layout = False
        for default in tree.xpath(".//c:doughnutChart/c:dLbls"):
            default.getparent().remove(default)
        colors = BLUE, GOLD, TEAL
    else:
        for axis in tree.xpath(".//c:axId|.//c:crossAx"):
            axis.set("val", axis.get("val").lstrip("-"))
        chart.value_axis.minimum_scale = 0
        chart.value_axis.maximum_scale = 0.55
        chart.value_axis.visible = False
        chart.value_axis.has_major_gridlines = False
        chart.category_axis.major_tick_mark = XL_TICK_MARK.NONE
        chart.plots[0].gap_width = 75
        colors = NAVY, NAVY, TEAL, BLUE, BLUE
    for point, color in zip(chart.series[0].points, colors, strict=True):
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = RGBColor.from_string(color)
    point_labels(tree.xpath(".//c:ser")[0], flag, spelling)


def build(path):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Pt(960), Pt(540)
    for page, (flag, title, control) in enumerate(FLAGS, 1):
        ring = flag == "showPercent"
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        text(slide, "Section", 34, 13, 540, 14, "FINANCIAL REVIEW     /     POINT LABELS", 9, TEAL, True)
        text(slide, "Page", 705, 13, 221, 14, f"{flag}     /     0{page}", 9, BLUE, True, True)
        subject = "FY27E revenue mix" if ring else "EBITDA margin outlook"
        text(slide, "Heading", 34, 28, 892, 30, f"{subject}   /   {title}", 22, bold=True)
        note = (
            "Subscriptions contribute $220m of $500m in forecast sales."
            if ring
            else "Margin expands by 600 basis points in FY27E before moderating the following year."
        )
        text(slide, "Detail", 34, 58, 892, 16, note, 11, BLUE)
        for i, (value, variant) in enumerate(VARIANTS):
            x, y, _, _ = region(i)
            detail = ("1", "true", "attribute omitted", control)[i]
            text(
                slide,
                f"Panel {variant}",
                x,
                y - 24,
                436,
                21,
                f"{variant}    /    {detail}",
                10,
                "FFFFFF",
                True,
                fill=NAVY if value != "false" else TEAL,
            )
            plot(slide, flag, i)
        text(
            slide,
            "Scope",
            34,
            485,
            892,
            24,
            "The first three panels should display identical labels. The lower-right panel switches off the selected setting.",
            10,
            NAVY,
            True,
            fill="EAF2F5",
        )
        text(
            slide,
            "Source",
            34,
            513,
            892,
            14,
            "Source   /   Illustrative operating model. Figures are synthetic.",
            9,
            BLUE,
        )
    deck.save(path)
