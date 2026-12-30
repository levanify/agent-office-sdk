"""Regions and mark locations in points on a 960 by 540 slide."""

from math import log10

from PIL import ImageColor


def regions(deck, slide):
    if deck == "exhibits":
        return [
            [
                (75, 149, 582, 321),
                (80, 144, 925, 320),
                (35, 146, 916, 320),
                (277, 170, 721, 434),
                (98, 185, 510, 361),
            ][slide - 1]
        ]
    if deck == "labels":
        from labels import region

        return [region(i) for i in range(4)]
    return [[(34, 152, 576, 415), (34, 148, 926, 354), (34, 151, 574, 430)][slide - 1]]


def measure(image, probe):
    _, color, boxes, minimum, needed, distance, background = probe
    colors = [ImageColor.getrgb("#" + value) for value in (color, background) if value]
    scale = image.width / 960
    hits = 0
    for box in boxes:
        area = image.crop(tuple(round(f * scale) for f in box))
        data = area.get_flattened_data() if hasattr(area, "get_flattened_data") else area.getdata()

        def enough(r, g, b):
            pixels = sum(max(abs(x - r), abs(y - g), abs(z - b)) < distance for x, y, z in data)
            return pixels / scale**2 >= minimum

        hits += all(enough(*rgb) for rgb in colors)
    return hits >= needed


def point(x, y, radius=5):
    return (x - radius, y - radius, x + radius, y + radius)


def marks(deck, slide):
    checks = []

    def add(name, color, boxes, minimum, needed=None, distance=55, background=None):
        checks.append((name, color, boxes, minimum, needed or len(boxes), distance, background))

    if deck == "labels":
        for i, (x, y, _, _) in enumerate(regions(deck, slide)):
            name = ["Numeric", "Boolean", "Default", "Off"][i]
            if slide == 5:
                add(name + " ring", "00786E", [point(x + 137, y + 94, 3)], 4)
                if i != 3:
                    label = (x + 123, y + 66, x + 142, y + 77)
                    add(name + " percentage", "FFFFFF", [label], 6, background="00786E")
            else:
                add(name + " bar", "00786E", [(x + 200, y + 48, x + 236, y + 55)], 100)
                if i != 3:
                    left = 207 if slide <= 2 else 185
                    add(name + " peak label", "122F49", [(x + left, y + 20, x + 214, y + 38)], 3)
    if deck == "stress":
        stress_marks(slide, add)
    if deck != "exhibits":
        return checks
    if slide == 1:
        add("Liquidity rule", "B4432B", [(70, 202, 586, 211)], 100)
        add("Shortfall bracket", "B4432B", [(358, 170, 367, 207)], 12)
    if slide == 2:
        add("Conversion span", "087A79", [(109, 151, 881, 158)], 235)
        for i, y in enumerate([185, 207, 216, 241, 274, 270, 270, 294, 301]):
            add(
                f"Bridge connector {i + 1}",
                "536E80",
                [(143 + 85 * i, y - 3, 173 + 85 * i, y + 3)],
                2,
                distance=96,
            )
    if slide == 3:
        for event, x, y, u, v in [
            ("Order", 225, 189, 229, 227),
            ("Cost", 389, 267, 399, 244),
            ("Results", 595, 166, 619, 188),
            ("Outage", 825, 187, 782, 216),
        ]:
            add(
                event + " leader",
                "B4432B",
                [point(x + (u - x) * t, y + (v - y) * t) for t in (0.18, 0.5, 0.86)],
                1,
            )
    if slide == 4:
        for i in range(8):
            y = 187 + 33 * i
            add(f"Range {i + 1}", "087A79", [(279, y - 5, 718, y + 5)], 650)
        for x, color in [(454, "536E80"), (518, "245C88"), (564, "B4432B")]:
            add(
                f"Price guide at {x} pt",
                color,
                [(x - 2, y - 7, x + 2, y + 7) for y in range(203, 425, 33)],
                1,
                needed=6,
                distance=46,
            )
    if slide == 5:
        for peer, x1, x2, y, mid, top, bot in [
            ("A", 141, 262, 352, 189, 324, 372),
            ("B", 166, 334, 302, 238, 283, 322),
            ("C", 238, 358, 338, 286, 316, 360),
            ("D", 286, 406, 264, 334, 228, 288),
            ("E", 334, 454, 297, 406, 272, 330),
            ("F", 382, 526, 219, 454, 194, 250),
        ]:
            add(peer + " growth interval", "087A79", [(x1 - 6, y - 3, x2 + 7, y + 3)], 0.65 * (x2 - x1))
            add(peer + " end caps", "087A79", [(u - 6, y - 4, u + 7, y + 4) for u in (x1, x2)], 2)
            add(
                peer + " multiple interval",
                "B78130",
                [(mid - 3, top - 2, mid + 7, bot + 2)],
                0.55 * (bot - top),
            )
    return checks


def stress_marks(slide, add):
    if slide == 1:
        for name, x, y in [("Backward", 121, 332), ("Middle", 318, 264), ("Forward", 516, 195)]:
            add(name + " fit", "B4432B", [point(x, y, 3)], 2)
        for i, (x, y) in enumerate(
            [(187, 314), (231, 274), (275, 302), (318, 243), (384, 270), (428, 208)]
        ):
            add(f"Peer {i + 1}", "112E48", [point(x, y)], 20)
    if slide == 2:
        for i, (net, uplift, bps) in enumerate(
            [
                (1250, 25, 1802),
                (1320, 65, 1882),
                (1440, 190, 2000),
                (1510, 215, 2071),
                (1590, 265, 2148),
                (1670, 325, 2200),
                (1760, 390, 2300),
            ]
        ):
            x = 198 + i * 100
            unit = 164.8 / 3500
            zero = 162.42 + unit * 3000
            edge = zero - unit * net
            add(f"FY{24 + i} core", "112E48", [point(x, edge + 3, 2)], 6)
            add(f"FY{24 + i} acquired", "087A79", [point(x, edge - unit * uplift + 1, 2)], 1)
            add(f"FY{24 + i} margin", "B78130", [point(x, zero - unit * bps, 4)], 10)
            add(
                f"FY{24 + i} below zero", "B4432B", [(x - 25, zero - 0.5, x + 25, zero + 4)], 5, distance=95
            )
    if slide == 3:
        for i, amount in enumerate([900, 860, 785, 645, 330, 145, 50]):
            for series, value, color in [("Debt", amount, "112E48"), ("Interest", amount * 0.06, "087A79")]:
                add(
                    f"{series} FY{27 + i}",
                    color,
                    [point(89.08 + 77.4 * i, 398.75 - 78.12 * log10(value), 4)],
                    10,
                )
