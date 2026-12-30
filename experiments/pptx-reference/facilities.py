from lxml import etree as E
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE as T
from pptx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from pptx.opc.package import XmlPart
from pptx.oxml.ns import qn
from pptx.util import Pt

from exhibits import (
    A,
    C,
    D,
    Slide,
    axes,
    blue,
    cols,
    gold,
    ink,
    line,
    navy,
    paint,
    red,
    sea,
    slate,
    teal,
    white,
)


class Overlay:
    def __init__(self, c, w, h):
        self.w, self.h = w, h
        self.root = E.Element("{" + C + "}userShapes", nsmap={"c": C, "cdr": D, "a": A})
        package = c.part.package
        path = package.next_partname("/ppt/drawings/drawing%d.xml")
        part = XmlPart(path, CONTENT_TYPE.DML_CHARTSHAPES, package, self.root)
        target = c.part.relate_to(part, RELATIONSHIP_TYPE.CHART_USER_SHAPES)
        E.SubElement(c._chartSpace, qn("c:userShapes")).set(qn("r:id"), target)

    def shape(
        self,
        x,
        y,
        x2,
        y2,
        name,
        stroke=None,
        pt=1,
        dash=False,
        text="",
        size=10,
        color=navy,
        fill=None,
    ):
        left, top = min(x, x2), min(y, y2)
        w, h = abs(x - x2), abs(y - y2)
        kind = "rect" if text else "line"
        idx = len(self.root) + 2

        def anchor(k, u, v):
            return f"<cdr:{k}><cdr:x>{u / self.w:.9f}</cdr:x><cdr:y>{v / self.h:.9f}</cdr:y></cdr:{k}>"

        body = (
            f'''<cdr:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr" wrap="none"/>
           <a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1" sz="{int(size * 100)}">
           {paint(color)}<a:latin typeface="Arial"/></a:rPr><a:t>{text}</a:t></a:r></a:p></cdr:txBody>'''
            if text
            else ""
        )
        self.root.append(
            E.fromstring(f'''<cdr:relSizeAnchor xmlns:cdr="{D}" xmlns:a="{A}">
          {anchor("from", left, top)}{anchor("to", left + w, top + h)}
          <cdr:sp><cdr:nvSpPr><cdr:cNvPr id="{idx}" name="{name}"/><cdr:cNvSpPr/></cdr:nvSpPr>
          <cdr:spPr><a:xfrm flipV="{int(y2 < y)}"><a:off x="{Pt(left)}" y="{Pt(top)}"/>
          <a:ext cx="{Pt(w)}" cy="{Pt(h)}"/></a:xfrm><a:prstGeom prst="{kind}"><a:avLst/></a:prstGeom>
          {paint(fill)}{line(stroke, pt, dash)}</cdr:spPr>{body}</cdr:sp></cdr:relSizeAnchor>''')
        )

    def label(self, x, y, w, t, size=10, color=navy, fill=None):
        self.shape(
            x - w / 2,
            y - 8,
            x + w / 2,
            y + 8,
            "Label " + str(t),
            text=str(t),
            size=size,
            color=color,
            fill=fill,
        )


def maturity(presentation):
    slide = Slide(
        presentation,
        "Capital structure",
        "FY30 maturities exceed available liquidity by $65m",
        "The 2030 notes account for $240m of the $315m due. Refinancing those notes would leave $175m after the other FY30 repayments.",
        "Source — Illustrative debt register at 30 June 2026. Excludes leases. Each year is tested separately against current liquidity, net of a $50m cash reserve.",
    )
    slide.head(34, 102, 559, "Contractual maturities by facility", "$m, fiscal year ending June")
    slide.key(38, 130, [("Term loan", navy, 96), ("Senior notes", blue, 105), ("Equipment debt", sea, 118)])
    slide.head(616, 102, 310, "Liquidity available today", "$m")
    slide.table(
        616,
        131,
        [224, 86],
        [
            ["Liquidity bridge", "Amount"],
            ["Cash and equivalents", "120"],
            ["Minimum operating cash", "(50)"],
            ["Undrawn revolver", "180"],
            ["Available liquidity", "250"],
            ["FY30 maturities", "(315)"],
            ["Funding shortfall", "(65)"],
        ],
        20,
        (4, 6),
    )
    slide.head(616, 288, 310, "Capitalization at the offer", "$m, except ratios")
    slide.table(
        616,
        317,
        [223, 87],
        [
            ["Capital structure", "Amount"],
            ["Gross debt", "900"],
            ["Less cash", "(120)"],
            ["Net debt", "780"],
            ["Equity value at $29.50", "2,360"],
            ["Enterprise value", "3,140"],
            ["FY26E EBITDA", "320"],
            ["Net debt / EBITDA", "2.44x"],
            ["EV / EBITDA", "9.81x"],
        ],
        17.5,
        (3, 5, 8),
    )
    years = ["FY27", "FY28", "FY29", "FY30", "FY31", "FY32", "FY33"]
    fac = [[20, 35, 40, 55, 45, 35, 30], [0, 20, 80, 240, 120, 40, 0], [20] * 7]
    total = list(map(sum, zip(*fac)))
    d = CategoryChartData()
    d.categories = years
    for name, v in zip(["Term loan", "Senior notes", "Equipment debt"], fac):
        d.add_series(name, v)
    c = slide.chart(T.COLUMN_STACKED, 32, 148, 561, 204, d, (0.07, 0.05, 0.915, 0.818))
    axes(c, 0, 350, 50)
    cols(c, [navy, blue, sea], 60)
    ov = Overlay(c, 561, 204)

    def y1(v):
        return 204 * (0.05 + 0.818 * (1 - v / 350))

    for i, v in enumerate(total):
        ov.label(561 * (0.07 + 0.915 * (i + 0.5) / 7), y1(v) - 9, 36, str(v), 10)
    ov.shape(39, y1(250), 553, y1(250), "Liquidity threshold", red, 1.25, True)
    ov.label(131, y1(250) - 10, 172, "Available liquidity   $250m", 9.4, red, white)
    ov.shape(330, y1(315), 330, y1(250), "Gap", red, 1.1)
    for v in [315, 250]:
        ov.shape(326, y1(v), 334, y1(v), "End cap", red, 1.1)
    ov.label(374, (y1(250) + y1(315)) / 2, 75, "$65m gap", 10, red)
    slide.head(34, 350, 559, "Annual debt service before refinancing", "$m")
    slide.table(
        34,
        377,
        [139] + [60] * 7,
        [
            ["Year ending June"] + years,
            ["Principal"] + total,
            ["Cash interest", 51, 48, 43, 35, 19, 9, 3],
            ["Debt service"] + [a + b for a, b in zip(total, [51, 48, 43, 35, 19, 9, 3])],
            ["Liquidity less principal", 210, 175, 110, "(65)", 65, 155, 200],
        ],
        19,
        (3,),
        accent=((4, 4),),
    )


def bridge(presentation):
    slide = Slide(
        presentation,
        "Cash flow",
        "Reinvestment absorbs 39% of FY26E EBITDA",
        "Maintenance and expansion capex consume $126m. After cash interest and leases, $69m remains for debt reduction or distributions.",
        "Source — Illustrative FY26 operating plan. Free cash flow excludes debt repayments and dividends. Other includes $8m of non-cash charges added back.",
    )
    slide.head(34, 102, 892, "FY26E EBITDA to levered free cash flow", "$m, fiscal year ending June")
    slide.key(
        38,
        128,
        [("EBITDA and subtotals", navy, 154), ("Cash inflow", teal, 100), ("Cash outflow", gold, 112)],
    )
    steps = [
        "EBITDA",
        "Cash tax",
        "Working cap.",
        "Maintenance",
        "Expansion",
        "Other",
        "Unlevered FCF",
        "Interest",
        "Leases",
        "Levered FCF",
    ]
    vals = [320, -47, -19, -54, -72, 8, 136, -51, -16, 69]
    base = []
    up = []
    down = []
    sums = []
    end = []
    running = 0
    for i, v in enumerate(vals):
        subtotal = i in (0, 6, 9)
        if subtotal and i:
            assert running == v
        base.append(0 if subtotal else min(running, running + v))
        up.append(v if not subtotal and v > 0 else None)
        down.append(-v if v < 0 else None)
        sums.append(v if subtotal else None)
        running = v if subtotal else running + v
        end.append(running)
    d = CategoryChartData()
    d.categories = steps
    for name, v in zip(["Offset", "Inflow", "Outflow", "Balance"], [base, up, down, sums]):
        d.add_series(name, v)
    c = slide.chart(T.COLUMN_STACKED, 32, 141, 896, 220, d, (0.046, 0.115, 0.948, 0.759))
    axes(c, 0, 360, 60, grid=False)
    cols(c, [None, teal, gold, navy], 66)
    ov = Overlay(c, 896, 220)
    pitch = 896 * 0.948 / 10
    half = pitch / 3.32

    def bx(i):
        return 896 * 0.046 + pitch * (i + 0.5)

    def by(v):
        return 220 * (0.115 + 0.759 * (1 - v / 360))

    for i, v in enumerate(vals):
        if i < 9:
            ov.shape(
                bx(i) + half,
                by(end[i]),
                bx(i + 1) - half,
                by(end[i]),
                "Bridge connector",
                slate,
                0.8,
                True,
            )
        t = str(v) if i in (0, 6, 9) else f"({-v})" if v < 0 else f"+{v}"
        ov.label(
            bx(i),
            by(base[i] + abs(v)) - 10,
            51,
            t,
            10.5,
            navy if i in (0, 6, 9) else teal if v > 0 else ink,
        )
    ov.shape(bx(0), 14, bx(9), 14, "Conversion span", teal, 1)
    for i in (0, 9):
        ov.shape(bx(i), 14, bx(i), 24, "Bracket end", teal, 1)
    ov.label((bx(0) + bx(9)) / 2, 14, 173, "21.6% cash conversion", 10.3, teal, white)
    slide.head(34, 358, 425, "Investment programme", "$m")
    slide.head(480, 358, 446, "Cash conversion", "$m, except ratios")
    slide.table(
        34,
        384,
        [190, 78, 78, 79],
        [
            ["Capital expenditure", "FY25A", "FY26E", "Change"],
            ["Maintenance", 49, 54, 5],
            ["Expansion", 46, 72, 26],
            ["Total capex", 95, 126, 31],
            ["Capex / EBITDA", "32.8%", "39.4%", "+6.6 pp"],
        ],
        18,
        (3,),
    )
    slide.table(
        480,
        384,
        [192, 85, 85, 84],
        [
            ["Cash flow measure", "FY25A", "FY26E", "Change"],
            ["EBITDA", 290, 320, 30],
            ["Unlevered free cash flow", 148, 136, "(12)"],
            ["Levered free cash flow", 82, 69, "(13)"],
            ["Levered FCF / EBITDA", "28.3%", "21.6%", "(6.7) pp"],
        ],
        18,
        (3,),
    )
