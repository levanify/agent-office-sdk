from pptx.chart.data import XyChartData
from pptx.enum.chart import XL_CHART_TYPE as T

from exhibits import (
    C,
    Slide,
    axes,
    flags,
    gold,
    ice,
    line,
    navy,
    numlit,
    paint,
    teal,
    xml,
)


def positioning(presentation):
    slide = Slide(
        presentation,
        "Peer positioning",
        "A 9.81x offer multiple implies a premium to most peers",
        "Four of six peers trade below the offer multiple. Growth estimates span both sides of SilverBend’s 10% forecast for three peers.",
        "Source — Illustrative forecasts. Whiskers show analyst low and high estimates, not confidence intervals. EV / EBITDA uses FY26E EBITDA.",
    )
    slide.head(34, 103, 535, "FY26E EV / EBITDA vs. forecast EBITDA growth", "FY26E–FY27E")
    slide.head(588, 103, 338, "Broker estimates by peer", "Low / base / high")
    slide.key(
        37, 131, [("Consensus", navy, 92), ("Growth range", teal, 114), ("Multiple range", gold, 112)]
    )
    peerset = [
        ("A", "Cartons", 3, 5, 8, 6.6, 7.3, 8.3),
        ("B", "Containers", 4, 7, 11, 8.4, 9.1, 9.8),
        ("C", "Films", 7, 9, 12, 7.0, 7.8, 8.6),
        ("D", "Closures", 9, 11, 14, 9.6, 10.5, 11.8),
        ("E", "Labels", 11, 14, 16, 8.1, 9.3, 10.2),
        ("F", "Specialty", 13, 16, 19, 11.0, 12.1, 13.0),
    ]
    d = XyChartData()
    s = d.add_series("Consensus")
    for name, seg, lo, mid, hi, down, mult, up in peerset:
        s.add_data_point(mid / 100, mult)
    c = slide.chart(T.XY_SCATTER, 33, 153, 537, 269, d, (0.073, 0.05, 0.897, 0.824))
    axes(c, 6, 14, 1, '0.0"x"')
    x = c.category_axis
    x.minimum_scale = 0
    x.maximum_scale = 0.20
    x.major_unit = 0.025
    x.tick_labels.number_format = "0.0%"
    s = c._chartSpace.xpath(".//c:ser")[0]
    for marker in s.findall("{" + C + "}marker"):
        s.remove(marker)

    def rich(v):
        return f'<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1000" b="1">{paint(navy)}<a:latin typeface="Arial"/></a:rPr><a:t>{v}</a:t></a:r></a:p></c:rich></c:tx>'

    pts = "".join(
        f'<c:dLbl><c:idx val="{i}"/><c:layout><c:manualLayout><c:x val="0.022"/><c:y val="-0.042"/></c:manualLayout></c:layout>{rich(v[0])}<c:dLblPos val="ctr"/>{flags(True)}</c:dLbl>'
        for i, v in enumerate(peerset)
    )
    xval = s.find("{" + C + "}xVal")
    xval.addprevious(
        xml(
            "marker",
            f'<c:symbol val="circle"/><c:size val="7"/><c:spPr>{paint(navy)}{line(navy)}</c:spPr>',
        )
    )
    xval.addprevious(xml("dLbls", pts + flags(False)))
    for direction, k, divisor, col in [("x", 3, 100, teal), ("y", 6, 1, gold)]:
        plus = [round((v[k + 1] - v[k]) / divisor, 3) for v in peerset]
        minus = [round((v[k] - v[k - 1]) / divisor, 3) for v in peerset]
        xval.addprevious(
            xml(
                "errBars",
                f'''<c:errDir val="{direction}"/><c:errBarType val="both"/>
            <c:errValType val="cust"/><c:noEndCap val="0"/>{numlit("plus", plus)}
            {numlit("minus", minus)}<c:spPr>{line(col, 1.45)}</c:spPr>''',
            )
        )
    slide.txt(35, 418, 531, 16, "FY26E–FY27E EBITDA growth", 9.8, navy, True, "c")
    rows = [["ID", "Coverage", "Growth (%)", "EV / EBITDA (x)"]]
    for name, seg, lo, mid, hi, down, mult, up in peerset:
        rows.append([name, seg, f"{lo} / {mid} / {hi}", f"{down:.1f} / {mult:.1f} / {up:.1f}"])
    slide.table(588, 135, [29, 91, 92, 126], rows, 23, left=(0, 1), size=9.6)
    slide.head(588, 311, 338, "Offer valuation", "At $29.50 per share")
    slide.table(
        588,
        338,
        [219, 119],
        [
            ["Reference", "Value"],
            ["FY26E EV / EBITDA", "9.81x"],
            ["Median peer multiple", "9.20x"],
            ["Premium to median", "6.7%"],
            ["Implied equity at median", "$27.05 / share"],
        ],
        19,
        (3,),
    )
    slide.rule(34, 448, 892, 28, ice)
    slide.txt(
        43,
        448,
        870,
        28,
        "Peers B, C and D bracket the 10% growth forecast. Only peer D also brackets the 9.81x offer multiple within that group.",
        10.4,
        teal,
        True,
    )
