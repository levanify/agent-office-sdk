"""Local synthetic inputs only. Do not pass user files to desktop automation."""

import plistlib
import re
import subprocess
from hashlib import sha256
from importlib import import_module
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZipInfo

HERE = Path(__file__).resolve().parent
DECKS = {"exhibits": 5, "labels": 5, "stress": 3}
CHARTS = {"exhibits": 5, "labels": 20, "stress": 3}


def stable(data):
    buf = BytesIO()
    with ZipFile(BytesIO(data)) as src, ZipFile(buf, "w") as dst:
        for key in sorted(src.namelist()):
            part = src.read(key)
            if key.endswith(".xlsx"):
                part = stable(part)
            if key == "docProps/core.xml":
                part = re.sub(rb"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ", b"2026-01-01T00:00:00Z", part)
            info = ZipInfo(key)
            info.create_system = 0
            dst.writestr(info, part)
    return buf.getvalue()


def build(deck, folder):
    if deck not in DECKS:
        raise ValueError(deck)
    folder.mkdir(parents=True, exist_ok=False)
    result = folder / (deck + ".pptx")
    import_module(deck).build(result)
    data = stable(result.read_bytes())
    result.write_bytes(data)
    return result, sha256(data).hexdigest()


def export(data, target, capture):
    with TemporaryDirectory(dir=capture) as temp:
        source = Path(temp) / (Path(temp).name + ".pptx")
        source.write_bytes(data)
        pdf = capture / source.with_suffix(".pdf").name
        if target.exists() or pdf.exists():
            raise FileExistsError(target)
        try:
            result = subprocess.check_output(
                ["osascript", HERE / "export.applescript", source, source.name, pdf], text=True, timeout=110
            )
            if not pdf.is_file():
                raise RuntimeError("PowerPoint did not write a PDF. Check folder access.")
            target.write_bytes(pdf.read_bytes())
        finally:
            pdf.unlink(missing_ok=True)
        version, app = result.strip().split("|", 1)
        with (Path(app) / "Contents/Info.plist").open("rb") as info:
            build_id = plistlib.load(info)["CFBundleVersion"]
        return f"PowerPoint for Mac {version} ({build_id})"
