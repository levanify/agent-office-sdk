"""Which broken charts does the official Office schema notice?

Needs ../../reference (the ECMA-376 schemas and Apache POI) and ../../test-files.
Uses xmllint, which comes with macOS. Prints counts only. Run: python3 -I check.py
"""
import collections, glob, os, re, subprocess, tempfile, zipfile
import xml.etree.ElementTree as ET

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "../.."))
SCHEMA = glob.glob(ROOT + "/reference/ecma-376/part4/**/dml-chart.xsd", recursive=True)[0]
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def plain(data):
    """Choose the fallback where a file offers newer content, as an old reader would."""
    root = ET.fromstring(data)

    def walk(element):
        for i, child in reversed(list(enumerate(list(element)))):
            if child.tag == MC + "AlternateContent":
                fallback = child.find(MC + "Fallback")
                element.remove(child)
                for j, item in enumerate(list(fallback) if fallback is not None else []):
                    element.insert(i + j, item)
            else:
                walk(child)

    walk(root)
    root.attrib.pop(MC + "Ignorable", None)
    return ET.tostring(root)


def validate(charts):
    """Return the schema errors for each (name, bytes) pair."""
    errors, names = {}, {}
    with tempfile.TemporaryDirectory() as folder:
        for i, (name, data) in enumerate(charts):
            path = f"{folder}/{i}.xml"
            try:
                content = plain(data)
            except ET.ParseError as problem:
                errors[name] = [f"not valid XML: {problem}"]
                continue
            open(path, "wb").write(content)
            names[path], errors[name] = name, []
        if names:
            run = subprocess.run(["xmllint", "--noout", "--nonet", "--schema", SCHEMA, *names], capture_output=True, text=True)
            if run.returncode not in (0, 3, 4):  # 0 is valid, 3 and 4 are invalid. Anything else means nothing was checked
                raise RuntimeError(f"xmllint could not check the charts: {run.stderr.strip()[:300]}")
            verdicts = {}
            for line in run.stderr.splitlines():
                found = re.match(r"(\S+?\.xml):\d+: (.*)", line)
                if found and found[1] in names:
                    errors[names[found[1]]].append(re.sub(r"\{[^}]*\}", "", found[2]))
                verdict = re.match(r"(\S+?\.xml) (validates|fails to validate)$", line)
                if verdict:
                    verdicts[verdict[1]] = verdict[2] == "validates"
            # Every chart needs a verdict, and the verdict must agree with the errors found. Silence is not a pass.
            for path, name in names.items():
                if path not in verdicts or verdicts[path] == bool(errors[name]):
                    raise RuntimeError(f"no clear answer for {name}: {run.stderr.strip()[:300]}")
    return errors


extra = set()  # charts that a search by file name would have missed, or counted wrongly
unread = []  # files we could not open. Reported at the end, never skipped in silence


def charts_in(files):
    found = []
    for file in files:
        try:
            book = zipfile.ZipFile(file)
            # The file itself says which parts are charts. A name such as chart1.xml is only a habit.
            types = ET.fromstring(book.read("[Content_Types].xml"))
            named = [e.get("PartName").lstrip("/") for e in types if (e.get("ContentType") or "").endswith("drawingml.chart+xml")]
            looks = {n for n in book.namelist() if re.search(r"/charts/chart\d*\.xml$", n)}
            extra.update(f"{os.path.basename(file)}|{n}" for n in looks ^ set(named))
            found += [(f"{os.path.basename(file)}|{n}", book.read(n)) for n in named]
        except (zipfile.BadZipFile, RuntimeError, NotImplementedError, KeyError, ET.ParseError) as problem:
            unread.append(f"{os.path.basename(file)}: {type(problem).__name__}")
    return found


good_schema, SCHEMA = SCHEMA, "/missing.xsd"  # first prove that a broken checker is noticed
try:
    validate([("x", b"<a/>")])
    raise SystemExit("PROBLEM: the check passed although the schema was missing")
except RuntimeError:
    SCHEMA = good_schema

models = validate(charts_in(glob.glob(ROOT + "/test-files/*.xlsx")))
failed = [e for e in models.values() if e]
assert models, "no charts were found, so nothing was checked"
print(f"Charts Excel saved in the test models: {len(models)}. Rejected by the official schema: {len(failed)}")
for reason, count in collections.Counter(re.search(r"Element '(\w+)'", e[0])[1] for e in failed).items():
    print(f"  {count} because of the position of <{reason}>")

from_models, unread[:] = list(unread), []
assert not from_models, f"test models that could not be opened: {len(from_models)}"
public = charts_in(sorted(glob.glob(ROOT + "/reference/apache-poi/test-data/**/*.xlsx", recursive=True)))
clean = validate(public)
name, data = next((n, d) for n, d in public if n == "57362.xlsx|xl/charts/chart1.xml" and not clean[n])
x = data.decode()
series = re.findall(r'<c:idx val="\d+"/><c:order val="\d+"/>', x)
axis = re.search(r'<c:axId val="\d+"/>', x)[0]
title = re.search(r"<c:chart>.*?(<c:title>.*?</c:title>)", x, re.S)[1]
broken = {
    "Title written after the plot": x.replace(title, "", 1).replace("</c:plotArea>", "</c:plotArea>" + title, 1),
    "Closing tag missing": x.replace("</c:legend>", "", 1),
    "Two series with the same number": x.replace(series[1], series[0], 1),
    "Series uses an axis that does not exist": x.replace(axis, '<c:axId val="999"/>', 1),
    "Blank number format on an axis": re.sub(r'<c:numFmt formatCode="[^"]*"', '<c:numFmt formatCode=""', x),
    "Saved point count does not match the points": re.sub(r'<c:ptCount val="\d+"/>', '<c:ptCount val="1"/>', x),
    "Series with no values": re.sub(r"<c:val>.*?</c:val>", "", x, flags=re.S),
}
assert all(v != x for v in broken.values()), "a breakage changed nothing"
result = validate([(k, v.encode()) for k, v in broken.items()])
print("\nOne public chart, broken on purpose:")
for k, e in result.items():
    print(f"  {'MISSED' if not e else 'not XML at all' if e[0].startswith('not valid XML') else 'caught by the schema'}  {k}")

caught = [k for k, e in result.items() if e and not e[0].startswith("not valid XML")]
assert set(result) == set(broken) and caught == ["Title written after the plot"], f"not what we expected: {caught}"
print(f"\nCharts in the public files: {len(public)}. A search by file name would have been wrong about {len(extra)} charts in all files")

if unread:
    print(f"\nNot checked, because they could not be opened: {len(unread)}")
    for item in unread:
        print("  ", item)
