"""Additional synthetic financing exhibits. Each uses a native chart and its embedded data."""

from copy import deepcopy

from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE as Kind
from pptx.enum.chart import XL_TICK_LABEL_POSITION
from pptx.util import Pt

from exhibits import (
    C,
    Slide,
    axes,
    cols,
    gold,
    ice,
    labels,
    line,
    navy,
    paint,
    red,
    teal,
    xml,
)


def marker(color, size):
    return xml(
        "marker",
        f'<c:symbol val="circle"/><c:size val="{size}"/><c:spPr>{paint(color)}{line(color)}</c:spPr>',
    )


def note(page, text):
    page.rule(34, 448, 892, 28, ice)
    page.txt(43, 448, 870, 28, text, 10.4, teal, True)


def multiples(deck):
    growth = [5, 7, 9, 11, 14, 16]
    multiples = [7.3, 9.1, 7.8, 10.5, 9.3, 12.1]
    floor = 5.75
    slope = sum(x * (y - floor) for x, y in zip(growth, multiples)) / sum(x**2 for x in growth)

    def fitted(x):
        return floor + slope * x

    def price(x):
        return (320 * fitted(x) - 780) / 80

    page = Slide(
        deck,
        "Growth sensitivity",
        f"The $29.50 offer is {29.5 / price(10) - 1:.1%} above the growth-adjusted peer value",
        f"At 10% EBITDA growth the peer model implies {fitted(10):.2f}x EBITDA. Two more points of growth would lift fair value to ${price(12):.2f} per share.",
        "Source — Synthetic consensus estimates. The model assumes a 5.75x multiple at zero growth. The line extends three points below and four above the sample.",
    )
    page.head(34, 102, 542, "FY26E EV / EBITDA vs. FY27E growth", "Multiple of EBITDA")
    page.key(37, 131, [("Comparable companies", navy, 153), ("Fitted multiple", red, 98)])
    data = XyChartData()
    series = data.add_series("Comparable companies")
    for x, y in zip(growth, multiples):
        series.add_data_point(x, y)
    chart = page.chart(Kind.XY_SCATTER, 34, 152, 542, 266, data, (0.08, 0.055, 0.89, 0.824))
    axes(chart, 4, 14, 2, '0.0"x"')
    horizontal = chart.category_axis
    horizontal.minimum_scale = 0
    horizontal.maximum_scale = 22
    horizontal.major_unit = 2
    horizontal.tick_labels.number_format = '0"%"'
    values = chart._chartSpace.xpath(".//c:ser/c:xVal")[0]
    values.addprevious(marker(navy, 8))
    values.addprevious(
        xml(
            "trendline",
            f'<c:spPr>{line(red, 2)}</c:spPr><c:trendlineType val="linear"/>'
            f'<c:forward val="4"/><c:backward val="3"/><c:intercept val="{floor}"/>'
            '<c:dispRSqr val="1"/><c:dispEq val="1"/><c:trendlineLbl>'
            '<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>'
            '<c:x val="0.14"/><c:y val="0.10"/></c:manualLayout></c:layout>'
            '<c:numFmt formatCode="0.000" sourceLinked="0"/></c:trendlineLbl>',
        )
    )
    page.txt(34, 418, 542, 16, "FY26E–FY27E EBITDA growth", 9.8, navy, True, "c")
    page.head(596, 102, 330, "Trading comparables", "FY26E")
    rows = [["Peer", "Growth", "Observed", "Fitted", "Spread"]]
    names = ["Cartons", "Containers", "Films", "Closures", "Labels", "Specialty"]
    for name, x, y in zip(names, growth, multiples):
        rows.append([name, f"{x}%", f"{y:.2f}x", f"{fitted(x):.2f}x", f"{y - fitted(x):+.2f}x"])
    page.table(596, 132, [89, 56, 67, 59, 59], rows, 20.5)
    page.head(596, 289, 330, "Sensitivity to growth", "USD per share")
    rows = [["Growth", "Multiple", "Equity value", "vs. offer"]]
    for x in (6, 8, 10, 12, 14):
        rows.append([f"{x}%", f"{fitted(x):.2f}x", f"${price(x):.2f}", f"{price(x) / 29.5 - 1:+.1%}"])
    page.table(596, 318, [74, 80, 96, 80], rows, 19.4, (3,))
    note(
        page,
        "Equity value per share uses $320m FY26E EBITDA, $780m net debt and 80m diluted shares. Each point of growth adds $1.39 per share.",
    )


def margins(deck):
    periods = ["FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    core = [1250, 1320, 1440, 1510, 1590, 1670, 1760]
    acquired = [25, 65, 190, 215, 265, 325, 390]
    rebates = [-15, -25, -30, -25, -35, -45, -50]
    sales = [sum(year) for year in zip(core, acquired, rebates)]
    earnings = [227, 256, 320, 352, 391, 429, 483]
    margin = [ebitda / net for ebitda, net in zip(earnings, sales)]
    page = Slide(
        deck,
        "Operating plan",
        "Acquisitions supply 40% of the $500m increase in net sales",
        "From FY26E to FY30E, core sales rise $320m and acquisitions add $200m. A $20m increase in customer rebates offsets part of that gain.",
        "Source — Synthetic operating plan. The stacked bars separate gross sales from customer rebates below zero. EBITDA margin uses net sales.",
    )
    page.head(34, 102, 892, "Sales by source and EBITDA margin", "$m, except percentages")
    page.key(
        37,
        130,
        [
            ("Core sales", navy, 100),
            ("Acquired sales", teal, 112),
            ("Rebates", red, 88),
            ("EBITDA margin (right)", gold, 167),
        ],
    )
    data = CategoryChartData()
    data.categories = periods
    for name, amounts in (("Core sales", core), ("Acquired sales", acquired), ("Rebates", rebates)):
        data.add_series(name, amounts)
    data.add_series("EBITDA margin", margin, number_format="0.0%")
    chart = page.chart(Kind.COLUMN_STACKED, 34, 148, 892, 206, data, (114 / 892, 0.07, 700 / 892, 0.80))
    axes(chart, -500, 3000, 500, "#,##0;(#,##0)")
    chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    cols(chart, (navy, teal, red), 67)
    chart.series[2].invert_if_negative = False
    area = chart._chartSpace.xpath(".//c:plotArea")[0]
    bars = area.find(f"{{{C}}}barChart")
    first, _, _, series = bars.findall(f"{{{C}}}ser")
    labels(first, "ctr", "#,##0", "FFFFFF", 9.5)
    group = xml(
        "lineChart",
        '<c:grouping val="standard"/><c:marker val="1"/><c:smooth val="0"/>'
        '<c:axId val="501"/><c:axId val="502"/>',
    )
    bars.addnext(group)
    group.insert(1, series)
    for child in series.findall(f"{{{C}}}invertIfNegative"):
        series.remove(child)
    series.find(f"{{{C}}}cat").addprevious(xml("spPr", line(gold, 2.2)))
    series.find(f"{{{C}}}cat").addprevious(marker(gold, 6))
    labels(series, "t", "0.0%", gold, 9.6)
    category = deepcopy(area.find(f"{{{C}}}catAx"))
    for tag, val in [("axId", "501"), ("crossAx", "502"), ("delete", "1"), ("axPos", "t")]:
        category.find(f"{{{C}}}{tag}").set("val", val)
    area.append(category)
    area.append(
        xml(
            "valAx",
            '<c:axId val="502"/><c:scaling><c:max val="0.30"/><c:min val="-0.05"/></c:scaling>'
            '<c:delete val="0"/><c:axPos val="r"/><c:numFmt formatCode="0%;(0%)" sourceLinked="0"/>'
            '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>'
            '<c:crossAx val="501"/><c:crosses val="max"/><c:crossBetween val="between"/><c:majorUnit val="0.05"/>',
        )
    )
    rows = [["Year to June, $m", *periods, "Δ FY26–30"]]
    for name, values in (
        ("Core sales", core),
        ("Acquired sales", acquired),
        ("Customer rebates", rebates),
        ("Net sales", sales),
        ("EBITDA", earnings),
    ):
        amounts = [*values, values[-1] - values[2]]
        rows.append([name, *[f"{v:,}" if v >= 0 else f"({-v})" for v in amounts]])
    rows.append(
        ["EBITDA margin", *[f"{v:.1%}" for v in margin], f"{(margin[-1] - margin[2]) * 10000:+.0f} bp"]
    )
    page.table(34, 356, [114] + [100] * 7 + [78], rows, 17.6, (4, 6), center=range(1, 9))


def rollover(deck):
    page = Slide(
        deck,
        "Refinancing",
        "Rolling the $240m notes adds $14.4m of annual interest",
        "At 6%, refinancing the full FY30 maturity of the senior notes would add $43.2m of interest across FY31–33 before fees.",
        "Source — Synthetic maturity schedule. Interest is 6% of start-of-year gross debt. The refinancing is a five-year bullet issued at the end of FY30.",
    )
    page.head(34, 102, 540, "Debt and cash interest before refinancing", "$m, logarithmic scale")
    page.key(37, 130, [("Opening debt", navy, 120), ("Cash interest", teal, 107)])
    years = [f"FY{i}" for i in range(27, 34)]
    debt = [900, 860, 785, 645, 330, 145, 50]
    interest = [v * 0.06 for v in debt]
    data = CategoryChartData()
    data.categories = years
    for name, values in (("Opening debt", debt), ("Cash interest", interest)):
        data.add_series(name, [round(v * 1_000_000) for v in values])
    chart = page.chart(Kind.LINE_MARKERS, 34, 151, 540, 279, data, (0.102, 0.048, 0.86, 0.84))
    axes(chart, 1_000_000, 1_000_000_000, None, "#,##0")
    axis = chart._chartSpace.xpath(".//c:valAx")[0]
    axis.find(f"{{{C}}}scaling").insert(0, xml("logBase", attr='val="10"'))
    axis.append(xml("crossBetween", attr='val="midCat"'))
    axis.append(xml("dispUnits", '<c:builtInUnit val="millions"/>'))
    for series, color in zip(chart._chartSpace.xpath(".//c:ser"), (navy, teal)):
        cat = series.find(f"{{{C}}}cat")
        cat.addprevious(xml("spPr", line(color, 2.3)))
        cat.addprevious(marker(color, 6))
    page.head(594, 102, 332, "Gross debt at the start of each year", "$m")
    rows = [["Year", "Scheduled", "Refinanced", "Difference"]]
    for year, value, increment in zip(years, debt, [0] * 4 + [240] * 3):
        rows.append([year, value, value + increment, f"+{increment}" if increment else "–"])
    page.table(594, 132, [68, 84, 96, 84], rows, 20, (7,))
    page.head(594, 304, 332, "Interest expense after the rollover", "$m")
    rows = [["Year", "Scheduled", "Refinanced", "Difference"]]
    for year, amount in zip(years[-3:], interest[-3:]):
        rows.append([year, f"{amount:.1f}", f"{amount + 14.4:.1f}", "+14.4"])
    rows.append(["Total", f"{sum(interest[-3:]):.1f}", f"{sum(interest[-3:]) + 43.2:.1f}", "+43.2"])
    page.table(594, 334, [68, 84, 96, 84], rows, 20, (4,))
    note(
        page,
        "The notes would cover the $65m funding gap in FY30 and leave $175m of liquidity. The full $240m would fall due in FY35.",
    )


def build(path):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Pt(960), Pt(540)
    for field in ("author", "last_modified_by", "comments", "title", "subject", "keywords"):
        setattr(deck.core_properties, field, "")
    multiples(deck)
    margins(deck)
    rollover(deck)
    deck.save(path)
