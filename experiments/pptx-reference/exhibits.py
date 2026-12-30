"""Build the five synthetic SilverBend exhibits for the PowerPoint comparison."""

from lxml import etree as E
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_TICK_MARK
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
D = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"
C15 = "http://schemas.microsoft.com/office/drawing/2012/chart"
NS = f'xmlns:c="{C}" xmlns:a="{A}" xmlns:c15="{C15}"'
navy, blue, teal, sea, ice = "112E48", "245C88", "087A79", "66B7AC", "E6F3F1"
slate, ink, gray, hair, light, white = "536E80", "162D3D", "476172", "BBCBD4", "F0F4F7", "FFFFFF"
red, gold = "B4432B", "B78130"
rgb = RGBColor.from_string


def paint(color):
    return f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>' if color else "<a:noFill/>"


def xml(t, body="", attr=""):
    return E.fromstring(f"<c:{t} {NS} {attr}>{body}</c:{t}>")


def write(t, txt, size=10, col=ink, b=False, align="l", face="Arial", wrap=False):
    t.clear()
    t.margin_left = t.margin_right = t.margin_top = t.margin_bottom = Pt(0)
    t.word_wrap = wrap
    t.auto_size = None
    t.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = t.paragraphs[0]
    p.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}[align]
    p.space_before = p.space_after = Pt(0)
    r = p.add_run()
    r.text = str(txt)
    r.font.name = face
    r.font.size = Pt(size)
    r.font.bold = b
    r.font.color.rgb = rgb(col)


class Slide:
    def __init__(self, presentation, section, title, sub, notes):
        self.shapes = presentation.slides.add_slide(presentation.slide_layouts[6]).shapes
        i = len(presentation.slides)
        self.txt(34, 12, 405, 14, "PROJECT SILVERBEND    /    " + section.upper(), 8.7, teal, True)
        self.txt(574, 12, 352, 14, "TRANSACTION COMMITTEE     •     30 JUNE 2026", 8.4, slate, True, "r")
        self.txt(33, 28, 893, 35, title, 23.5, navy, True, "l", "Cambria")
        self.rule(34, 67, 892, 1.4, navy)
        self.txt(34, 72, 892, 20, sub, 11, ink)
        self.rule(34, 489, 892, 0.7, hair)
        self.txt(34, 493, 885, 13, notes, 8.1, gray)
        self.txt(34, 510, 260, 14, "SILVERBEND    /    FINANCIAL ANALYSIS", 8.5, navy, True)
        self.txt(
            408,
            510,
            480,
            14,
            "Illustrative transaction   •   All data are synthetic",
            8.5,
            slate,
            False,
            "r",
        )
        self.txt(902, 510, 24, 14, i, 9, navy, True, "r")

    def rule(self, x, y, w, h, color):
        s = self.shapes.add_shape(1, Pt(x), Pt(y), Pt(w), Pt(h))
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(color)
        s.line.fill.background()
        shape_style = s._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
        if shape_style is not None:
            s._element.remove(shape_style)

    def txt(self, x, y, w, h, s, *args, **kwargs):
        write(self.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h)).text_frame, s, *args, **kwargs)

    def head(self, x, y, w, title, unit=""):
        self.txt(x, y, w, 18, title, 11.4, navy, True)
        if unit:
            self.txt(x, y, w, 18, unit, 9.2, slate, False, "r")
        self.rule(x, y + 20, w, 0.85, navy)

    def key(self, x, y, labels):
        for name, color, width in labels:
            self.rule(x, y + 4, 10, 6, color)
            self.txt(x + 15, y, width - 15, 14, name, 9, gray)
            x += width

    def table(self, x, y, widths, rows, h=18, tot=(), left=(0,), size=9.6, accent=(), center=()):
        n = len(rows)
        m = len(widths)
        t = self.shapes.add_table(n, m, Pt(x), Pt(y), Pt(sum(widths)), Pt(h * n)).table
        t.first_row = False
        t.horz_banding = False
        for j, w in enumerate(widths):
            t.columns[j].width = Pt(w)
        for i, row in enumerate(rows):
            assert len(row) == m
            t.rows[i].height = Pt(h)
            for j, val in enumerate(row):
                cell = t.cell(i, j)
                cell.margin_left = cell.margin_right = Pt(5)
                cell.margin_top = cell.margin_bottom = Pt(0)
                tc = cell._tc.get_or_add_tcPr()
                for k in ("L", "R", "T", "B"):
                    ln = E.SubElement(tc, "{" + A + "}ln" + k, w="0")
                    E.SubElement(ln, "{" + A + "}noFill")
                bg = navy if not i else ice if i in tot else light if i % 2 == 0 else white
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(bg)
                col = white if not i else teal if i in tot else red if (i, j) in accent else ink
                write(
                    cell.text_frame,
                    val,
                    size - 0.35 if i == 0 else size,
                    col,
                    i == 0 or i in tot or (i, j) in accent,
                    "l" if j in left else "c" if j in center else "r",
                )
        self.rule(x, y + n * h, sum(widths), 0.65, hair)

    def chart(self, kind, x, y, w, h, data, plot=None):
        c = self.shapes.add_chart(kind, Pt(x), Pt(y), Pt(w), Pt(h), data).chart
        c.has_legend = False
        c.has_title = False
        c.font.name = "Arial"
        c.font.size = Pt(9.3)
        c.font.color.rgb = rgb(gray)
        root = c._chartSpace
        ids = {}
        for node in root.xpath(".//c:axId | .//c:crossAx"):
            key = node.get("val")
            node.set("val", ids.setdefault(key, str(101 + len(ids))))
        if not root.xpath("./c:chart/c:autoTitleDeleted"):
            root.xpath(".//c:plotArea")[0].addprevious(xml("autoTitleDeleted", attr='val="1"'))
        if plot:
            area = root.xpath(".//c:plotArea")[0]
            layout = area.find("{" + C + "}layout")
            if layout is not None:
                area.remove(layout)
            vals = "".join(f'<c:{k} val="{v}"/>' for k, v in zip("xywh", plot))
            area.insert(
                0,
                xml(
                    "layout",
                    '<c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/>'
                    + vals
                    + "</c:manualLayout>",
                ),
            )
        return c


def axes(c, lo, hi, step, fmt="0", grid=True):
    a = c.value_axis
    a.minimum_scale = lo
    a.maximum_scale = hi
    a.major_unit = step
    a.tick_labels.number_format = fmt
    a.has_major_gridlines = grid
    if grid:
        line = a.major_gridlines.format.line
        line.width = Pt(0.45)
        line.color.rgb = rgb("CFDCE3")
    for ax in [a, c.category_axis]:
        ax.major_tick_mark = XL_TICK_MARK.NONE
        ax.minor_tick_mark = XL_TICK_MARK.NONE
        ax.tick_labels.font.size = Pt(9.3)
        ax.tick_labels.font.name = "Arial"
        ax.tick_labels.font.color.rgb = rgb(gray)
        ax.format.line.fill.background()


def cols(c, colors, gap=65):
    c.plots[0].gap_width = gap
    c.plots[0].overlap = 100
    for s, k in zip(c.series, colors):
        s.format.line.fill.background()
        if k:
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = rgb(k)
        else:
            s.format.fill.background()


def flags(show):
    return (
        f'<c:showLegendKey val="0"/><c:showVal val="{int(show)}"/><c:showCatName val="0"/>'
        '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>'
    )


def labels(s, pos, fmt="0", color=ink, size=9):
    lab = xml(
        "dLbls",
        f'''<c:numFmt formatCode="{fmt}" sourceLinked="0"/>
        <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{int(size * 100)}" b="1">
        {paint(color)}<a:latin typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr>
        <c:dLblPos val="{pos}"/>{flags(True)}''',
    )
    s.find("{" + C + "}cat").addprevious(lab)


def numlit(tag, seq):
    vals = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(seq))
    return f'<c:{tag}><c:numLit><c:formatCode>0.00</c:formatCode><c:ptCount val="{len(seq)}"/>{vals}</c:numLit></c:{tag}>'


def line(color, width=1, dash=False):
    d = '<a:prstDash val="dash"/>' if dash else ""
    return f'<a:ln w="{int(Pt(width))}">{paint(color)}{d}</a:ln>'


def build(path):
    from facilities import bridge, maturity
    from markets import trading, valuation
    from peers import positioning

    presentation = Presentation()
    presentation.slide_width, presentation.slide_height = Pt(960), Pt(540)
    for attr in ("author", "last_modified_by", "comments", "title", "subject", "keywords"):
        setattr(presentation.core_properties, attr, "")
    maturity(presentation)
    bridge(presentation)
    prices = trading(presentation)
    valuation(presentation, prices)
    positioning(presentation)
    presentation.save(path)
