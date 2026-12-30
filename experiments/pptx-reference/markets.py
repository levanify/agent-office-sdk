import itertools
from copy import deepcopy
from datetime import date, timedelta
from math import cos, sin

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE as T
from pptx.util import Pt

from exhibits import (
    C,
    Slide,
    axes,
    blue,
    cols,
    flags,
    gray,
    hair,
    ice,
    ink,
    labels,
    light,
    line,
    navy,
    numlit,
    paint,
    red,
    rgb,
    slate,
    teal,
    white,
    xml,
)


def dollars(v):
    return f"${v:.2f}"


def trading(presentation):
    slide = Slide(
        presentation,
        "Trading analysis",
        "The $29.50 offer is 25% above the unaffected close",
        "SilverBend rose 18.0% over the period, ahead of a 7.0% gain for the peer index. The offer exceeds the period high.",
        "Source — Synthetic daily closes and trading volumes. Weekdays only. Peer index rebased to $20.00 on 1 January. Volume shown in millions of shares.",
    )
    slide.head(34, 100, 892, "Share price performance and trading volume", "USD per share, except volume")
    slide.key(
        37,
        126,
        [
            ("Volume (right axis)", "BFD3DE", 132),
            ("SilverBend", navy, 100),
            ("Packaging peers", teal, 125),
        ],
    )
    dates = [
        date(2026, 1, 1) + timedelta(i)
        for i in range(181)
        if (date(2026, 1, 1) + timedelta(i)).weekday() < 5
    ]
    n = len(dates)
    knots = [
        (0, 20),
        (15, 19.25),
        (24, 21.72),
        (38, 22.3),
        (51, 20.30),
        (64, 21.8),
        (78, 22.6),
        (86, 24.98),
        (95, 23.4),
        (112, 22.65),
        (n - 1, 23.6),
    ]

    def price(i):
        for (a, v), (b, w) in itertools.pairwise(knots):
            if i <= b:
                r = (i - a) / (b - a)
                return round(
                    v + (w - v) * r + sin(r * 3.141593) * (0.33 * sin(i * 1.86) + 0.19 * cos(i * 3.7)),
                    2,
                )

    event = {24: "Order win", 51: "Cost update", 86: "Q3 results", 112: "Plant outage"}
    prices = [price(i) for i in range(n)]
    peers = [
        round(20 + 1.4 * i / (n - 1) + sin(i * 0.09) * 0.55 + 0.13 * sin(i * 1.9), 2) for i in range(n)
    ]
    peers[-1] = 21.40
    volume = [
        round(
            0.35 + 0.23 * (1 + cos(i * 1.7)) + 0.15 * (1 + sin(i * 0.63)) + (1.1 if i in event else 0),
            2,
        )
        for i in range(n)
    ]

    def stamp(day):
        return f"{day.day:02d} {('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun')[day.month - 1]}"

    d = CategoryChartData()
    d.categories = [stamp(v) if j % 12 == 0 else "" for j, v in enumerate(dates)]
    d.add_series("Volume", volume)
    d.add_series("SilverBend", prices)
    d.add_series("Peer index", peers)
    c = slide.chart(T.COLUMN_CLUSTERED, 33, 145, 893, 198, d, (0.046, 0.042, 0.91, 0.828))
    axes(c, 0, 8, 2, grid=False)
    c.plots[0].gap_width = 30
    c.series[0].format.fill.solid()
    c.series[0].format.fill.fore_color.rgb = rgb("BFD3DE")
    c.series[0].format.line.fill.background()
    c.category_axis.tick_labels.font.size = Pt(8.8)
    tree = c._chartSpace
    area = tree.xpath(".//c:plotArea")[0]
    bars = area.find("{" + C + "}barChart")
    cat = area.find("{" + C + "}catAx")
    cat.find("{" + C + "}noMultiLvlLbl").addprevious(xml("tickLblSkip", attr='val="1"'))
    vax = area.find("{" + C + "}valAx")
    vax.find("{" + C + "}axPos").set("val", "r")
    vax.find("{" + C + "}crosses").set("val", "max")
    lineplot = xml(
        "lineChart",
        '<c:grouping val="standard"/><c:marker val="0"/><c:smooth val="0"/><c:axId val="501"/><c:axId val="502"/>',
    )
    bars.addnext(lineplot)
    for j, s in enumerate(bars.findall("{" + C + "}ser")[1:]):
        lineplot.insert(1 + j, s)
        for k in ("invertIfNegative", "spPr"):
            for old in s.findall("{" + C + "}" + k):
                s.remove(old)
        s.find("{" + C + "}cat").addprevious(xml("spPr", line([navy, teal][j], [1.6, 1.15][j])))
        s.find("{" + C + "}cat").addprevious(xml("marker", '<c:symbol val="none"/>'))
        if j == 0:
            pts = ""
            for i, caption in event.items():
                dx, dy = {
                    24: (-0.053, -0.19),
                    51: (-0.064, 0.119),
                    86: (-0.077, -0.115),
                    112: (0.048, -0.18),
                }[i]
                text = stamp(dates[i]) + "  " + caption
                pts += f'''<c:dLbl><c:idx val="{i}"/><c:layout><c:manualLayout>
                  <c:x val="{dx}"/><c:y val="{dy}"/></c:manualLayout></c:layout>
                  <c:tx><c:rich><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>
                  <a:r><a:rPr sz="900" b="1">{paint(navy)}<a:latin typeface="Arial"/></a:rPr>
                  <a:t>{text}</a:t></a:r></a:p></c:rich></c:tx>
                  <c:spPr>{paint(white)}{line(None)}</c:spPr><c:dLblPos val="ctr"/>{flags(True)}</c:dLbl>'''
            opts = f"""
                <c:extLst><c:ext uri="{{CE6537A1-D6FC-4f65-9D91-7224C49458BB}}"><c15:showLeaderLines val="1"/></c:ext><c:ext uri="{{CE6537A1-D6FC-4f65-9D91-7224C49458BB}}">
                <c15:leaderLines><c:spPr>{line(red, 1)}</c:spPr></c15:leaderLines></c:ext></c:extLst>"""
            s.find("{" + C + "}cat").addprevious(xml("dLbls", pts + flags(False) + opts))
        s.append(xml("smooth", attr='val="0"'))
    for name, k, side in [("catAx", 501, "t"), ("valAx", 502, "l")]:
        ax = deepcopy(area.find("{" + C + "}" + name))
        for tag, value in [
            ("axId", k),
            ("crossAx", 1003 - k),
            ("delete", int(k == 501)),
            ("axPos", side),
            ("crosses", "autoZero"),
        ]:
            ax.find("{" + C + "}" + tag).set("val", str(value))
        if k == 502:
            ax.find("{" + C + "}scaling/{" + C + "}min").set("val", "14")
            ax.find("{" + C + "}scaling/{" + C + "}max").set("val", "28")
            ax.find("{" + C + "}numFmt").set("formatCode", "$0")
        area.append(ax)

    def prem(v):
        return f"{29.5 / v - 1:.1%}"

    slide.head(34, 350, 443, "Offer premium analysis", "USD per share")
    slide.head(497, 350, 429, "Trading around selected announcements", "USD per share")
    rows = [["Reference", "Price", "Premium", "Equity ($m)"]]
    for name, v in [
        ("Unaffected close", prices[-1]),
        ("20-day VWAP", sum(x * y for x, y in zip(prices[-20:], volume[-20:])) / sum(volume[-20:])),
        ("Period high", max(prices)),
        ("Period low", min(prices)),
    ]:
        rows.append([name, dollars(v), prem(v), f"{80 * v:,.0f}"])
    slide.table(34, 377, [170, 75, 93, 105], rows, 19, (1,))
    rows = [["Date", "Event", "Close", "1-day move", "Vol. (m)"]]
    for i, ev in event.items():
        rows.append(
            [
                stamp(dates[i]),
                ev,
                dollars(prices[i]),
                f"{prices[i] / prices[i - 1] - 1:+.1%}",
                f"{volume[i]:.2f}",
            ]
        )
    slide.table(497, 377, [62, 139, 68, 91, 69], rows, 19, left=(0, 1))

    return prices


def valuation(presentation, prices):
    slide = Slide(
        presentation,
        "Valuation summary",
        "The offer sits inside the DCF and transaction ranges",
        "At $29.50 per share, the bid implies $3.14bn of enterprise value and a 9.81x FY26E EBITDA multiple. It exceeds the trading range.",
        "Source — Illustrative valuation assumptions. Dollar amounts per share. Enterprise values converted using $780m of net debt and 80m diluted shares.",
    )
    slide.head(34, 101, 892, "Implied equity value per share", "USD per share")
    ranges = [
        ("Trading history", "Six-month low / high", min(prices), max(prices), "Daily closing prices"),
        ("Trading comparables", "FY26E EV / EBITDA", 20.25, 27.25, "7.50x – 9.25x on $320m"),
        ("Trading comparables", "FY27E EV / EBITDA", 21.05, 27.65, "7.00x – 8.50x on $352m"),
        ("Precedent deals", "LTM EV / EBITDA", 24.69, 32.30, "9.50x – 11.60x on $290m"),
        ("DCF", "Exit multiple", 26.10, 34.80, "8.5x – 10.0x terminal EBITDA"),
        ("DCF", "Perpetuity growth", 24.40, 32.65, "1.5% – 2.5% terminal growth"),
        ("Control premiums", "Unaffected close", 27.14, 30.68, "15% – 30% above $23.60"),
        ("Sponsor returns", "Five-year exit", 20.75, 26.20, "18% – 22% target gross IRR"),
    ]
    refs = [("Unaffected", 23.60, slate), ("Initial bid", 27.00, blue), ("Final offer", 29.50, red)]
    slide.key(275, 128, [(name + "   " + dollars(v), co, 145) for name, v, co in refs])
    for x, w, title in [
        (34, 119, "Method"),
        (153, 124, "Basis"),
        (277, 444, "Valuation range"),
        (721, 205, "Key assumptions"),
    ]:
        slide.rule(x, 149, w, 21, navy)
        slide.txt(x + 6, 149, w - 12, 21, title, 9.5, white, True, "c" if x == 277 else "l")
    for i, (name, basis, lo, hi, note) in enumerate(ranges):
        y = 170 + 33 * i
        if i % 2:
            slide.rule(34, y, 892, 33, light)
        slide.txt(40, y, 113, 33, name, 9.25, ink, True)
        slide.txt(159, y, 119, 33, basis, 9.1)
        slide.txt(727, y, 194, 33, note, 9.25)
        slide.rule(34, y + 32.6, 892, 0.35, hair)
    d = CategoryChartData()
    d.categories = [r[0] for r in reversed(ranges)]
    for name, vs in [
        ("Low", [r[2] for r in ranges]),
        ("Spread", [round(r[3] - r[2], 2) for r in ranges]),
        ("High", [r[3] for r in ranges]),
    ]:
        d.add_series(name, vs[::-1])
    c = slide.chart(T.BAR_STACKED, 277, 170, 444, 264, d, (0, 0, 1, 1))
    axes(c, 14, 38, 4, "$0", False)
    cols(c, [None, teal, None], 120)
    c.category_axis.visible = False
    c.value_axis.visible = False
    for k, position in [(0, "inEnd"), (2, "inBase")]:
        labels(c._chartSpace.xpath(".//c:ser")[k], position, "$0.00", ink, 8.8)
    area = c._chartSpace.xpath(".//c:plotArea")[0]
    series = ""
    for idx, (name, v, color) in enumerate(refs, 3):
        series += f'''<c:ser><c:idx val="{idx}"/><c:order val="{idx}"/><c:tx><c:v>{name}</c:v></c:tx>
           <c:spPr>{line(color, 1.3, True)}</c:spPr><c:marker><c:symbol val="none"/></c:marker>
           {numlit("xVal", [v, v])}{numlit("yVal", [0, 8])}<c:smooth val="0"/></c:ser>'''
    area.find("{" + C + "}barChart").addnext(
        xml(
            "scatterChart",
            '<c:scatterStyle val="line"/>' + series + '<c:axId val="801"/><c:axId val="802"/>',
        )
    )
    for k, side, lo, hi in [(801, "t", 14, 38), (802, "r", 0, 8)]:
        area.append(
            xml(
                "valAx",
                f'''<c:axId val="{k}"/><c:scaling><c:orientation val="minMax"/>
           <c:max val="{hi}"/><c:min val="{lo}"/></c:scaling><c:delete val="1"/><c:axPos val="{side}"/>
           <c:tickLblPos val="none"/><c:crossAx val="{1603 - k}"/><c:crosses val="min"/><c:crossBetween val="midCat"/>''',
            )
        )
    for v in range(14, 39, 4):
        slide.txt(277 + 444 * (v - 14) / 24 - 14, 439, 28, 15, "$" + str(v), 8.6, gray, False, "c")
    slide.rule(34, 461, 892, 19, ice)
    slide.txt(
        41,
        461,
        878,
        19,
        "Final offer   $29.50      |      Premium to initial bid   9.3%      |      Equity purchase price   $2,360m      |      Implied FY27E EV / EBITDA   8.92x",
        9.6,
        teal,
        True,
    )
