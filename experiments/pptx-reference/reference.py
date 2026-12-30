"""Compare visible chart content with point locations from desktop PowerPoint."""

import platform
from hashlib import sha256
from math import dist

import pymupdf
from PIL import Image, ImageChops

from fixtures import DECKS, export
from probes import marks, measure, regions

TOLERANCE = 5


def compare_words(expected, actual):
    candidates = [
        sorted(
            (j for j, b in enumerate(actual) if a[0] == b[0] and dist(a[1:], b[1:]) <= TOLERANCE),
            key=lambda j: dist(a[1:], actual[j][1:]),
        )
        for a in expected
    ]
    matched = {}

    def claim(i, visited):
        for j in candidates[i]:
            if j in visited:
                continue
            visited.add(j)
            if j not in matched or claim(matched[j], visited):
                matched[j] = i
                return True
        return False

    missing = [["missing", *a] for i, a in enumerate(expected) if not claim(i, set())]
    return missing + [["unexpected", *b] for j, b in enumerate(actual) if j not in matched]


def raster(page):
    if abs(page.rect.width - 960) > 0.5 or abs(page.rect.height - 540) > 0.5:
        raise ValueError(f"Incorrect page size {page.rect}")
    pix = page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5))
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples).resize((1440, 810))


def delta(left, right):
    if left.size != right.size:
        raise ValueError("Different image sizes")
    r, g, b = ImageChops.difference(left, right).split()
    mask = ImageChops.lighter(ImageChops.lighter(r, g), b).point(lambda v: 255 if v > 40 else 0)
    percent = 100 * mask.histogram()[255] / (mask.width * mask.height)
    return percent, Image.composite(
        Image.new("RGB", mask.size, "#c21a49"), left.convert("L").convert("RGB"), mask
    )


def words(page, boxes):
    result = [[] for _ in boxes]
    for a, b, c, d, text, *_ in page.get_text("words"):
        x = (a + c) * 480 / page.rect.width
        y = (b + d) * 270 / page.rect.height
        for i, (x0, y0, x1, y1) in enumerate(boxes):
            if x0 < x < x1 and y0 < y < y1:
                result[i].append([text, round(x, 1), round(y, 1)])
    return [sorted(group) for group in result]


def missing_marks(image, deck, number):
    return [m[0] for m in marks(deck, number) if not measure(image, m)]


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def require_reference(ref, source_hash, count):
    if ref.get("sha256") != source_hash:
        raise ValueError("Fixture SHA-256 differs from the reference. Check dependency versions.")
    for field in ("build", "fonts", "macOS", "pdf", "repeat"):
        if not ref.get(field):
            raise ValueError("Missing reference field " + field)
    if len(ref.get("pages", [])) != count:
        raise ValueError(f"Expected {count} reference pages")
    for page in ref["pages"]:
        if not page.get("rgb") or not page.get("words") or not all(page["words"]):
            raise ValueError("Missing native image hash or region text")


def harvest(deck, path):
    pages, fonts = [], set()
    with pymupdf.open(path) as doc:
        if len(doc) != DECKS[deck]:
            raise ValueError(f"{deck} requires {DECKS[deck]} pages")
        for i, page in enumerate(doc, 1):
            fonts.update(f[3].split("+")[-1] for f in page.get_fonts())
            im = raster(page)
            missing = missing_marks(im, deck, i)
            text = words(page, regions(deck, i))
            if missing or not all(text):
                raise ValueError(f"{deck} {i} incomplete PowerPoint reference {missing}")
            pages.append({"words": text, "rgb": sha256(im.tobytes()).hexdigest()})
    return pages, sorted(fonts)


def capture(deck, path, directory):
    folder = path.parent
    data = path.read_bytes()
    pdf, repeat = folder / "native.pdf", folder / "repeat.pdf"
    build = export(data, pdf, directory)
    if export(data, repeat, directory) != build:
        raise ValueError("PowerPoint build changed")
    pages, fonts = harvest(deck, pdf)
    if (pages, fonts) != harvest(deck, repeat):
        raise ValueError("PowerPoint changed between runs. Review both exports.")
    return {
        "sha256": sha256(data).hexdigest(),
        "build": build,
        "macOS": platform.mac_ver()[0],
        "pdf": digest(pdf),
        "repeat": digest(repeat),
        "fonts": fonts,
        "pages": pages,
    }


def compare_slide(deck, i, expected, page, folder, native):
    boxes = regions(deck, i)
    observed = words(page, boxes)
    changes = [
        {"region": n, "issues": diff}
        for n, (group, actual) in enumerate(zip(expected["words"], observed, strict=True), 1)
        if (diff := compare_words(group, actual))
    ]
    pdf = raster(page)
    pdf.save(folder / f"pdf-{i}.png")
    with Image.open(folder / f"sdk-{i}.png") as file:
        if file.size != (1440, 810):
            raise ValueError("Unexpected SDK bitmap dimensions")
        paper = Image.new("RGBA", file.size, "white")
        png = Image.alpha_composite(paper, file.convert("RGBA")).convert("RGB")
    result = {
        "page": i,
        "words": changes,
        "pdf": missing_marks(pdf, deck, i),
        "png": missing_marks(png, deck, i),
        "probes": len(marks(deck, i)),
        "anchors": sum(map(len, expected["words"])),
    }
    if native is not None:
        left = raster(native)
        left.save(folder / f"powerpoint-{i}.png")
        for key, image in [("png", png), ("pdf", pdf)]:
            difference, overlay = delta(left, image)
            result[key + "_delta_percent"] = round(difference, 4)
            overlay.save(folder / f"delta-{key}-{i}.png")
    return result
