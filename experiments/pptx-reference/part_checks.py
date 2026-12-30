"""Optional integration with the schema generator from #50, independent of native captures."""

import argparse
import json
import re
import subprocess
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree

from fixtures import DECKS, HERE, build

TARGETS = {
    "backward",
    "builtInUnit",
    "dispEq",
    "dispRSqr",
    "dispUnits",
    "errBarType",
    "errBars",
    "errDir",
    "errValType",
    "forward",
    "intercept",
    "logBase",
    "majorUnit",
    "max",
    "min",
    "minus",
    "noEndCap",
    "numLit",
    "plus",
    "roundedCorners",
    "showDLblsOverMax",
    "tickLblSkip",
    "trendline",
    "trendlineLbl",
    "trendlineType",
    "userShapes",
}
INVENTORY = "4880fc6b8e43a3baf5528c28e45f8aa6e5fd044ada1419c30224ec93dfa381bf"
MISSED = "29a3cfbdd164682f4cf7888aafa9cf1208fea0fe985b6e6e015cd64f9d9bd43e"


def fingerprint(rows):
    keys = [json.dumps([r[k] for k in ("deck", "part", "pos", "op", "valid")]) for r in rows]
    return sha256("\n".join(sorted(keys)).encode()).hexdigest()


def inputs(tmp, archives):
    try:
        from schema_cases import C, cases, definitions, load_schemas
    except ImportError as exc:
        raise RuntimeError("Set PYTHONPATH to the chart-rules directory from #50 (88e2673e2)") from exc
    schemas, types = load_schemas(tmp, archives)
    chart = schemas[C[1:-1]]
    defs = definitions(types)
    for name in DECKS:
        deck, _ = build(name, tmp / name)
        with ZipFile(deck) as src:
            for part in sorted(src.namelist()):
                if not re.fullmatch(r"ppt/charts/chart\d+\.xml", part):
                    continue
                root = etree.fromstring(src.read(part))
                chart.assertValid(root)
                for pos, op, body, valid, _ in cases(root, chart, *defs):
                    element = pos.split("/@")[0].split("/")[-1].split("[")[0]
                    if element.removeprefix("c:") in TARGETS:
                        yield {
                            "deck": name,
                            "part": part,
                            "pos": pos,
                            "op": op,
                            "valid": valid,
                            "xml": body,
                        }


def run(args, tmp):
    rows = list(inputs(tmp, [args.transitional, args.packaging]))
    if fingerprint(rows) != INVENTORY:
        raise ValueError("Input or schema verdicts changed. Inspect the 494 case inventory.")
    source = tmp / "mutations.json"
    source.write_text(json.dumps(rows))
    replies = subprocess.check_output(
        ["bun", "--no-env-file", "--no-install", HERE / "check-parts.mjs", source], timeout=300
    )
    missed = []
    with args.report.open("x") as out:
        for i, (row, result) in enumerate(zip(rows, json.loads(replies), strict=True)):
            if result["index"] != i or not isinstance(result["faults"], list):
                raise ValueError("Missing or out-of-order SDK result")
            del row["xml"]
            row["faults"] = result["faults"]
            print(json.dumps(row, sort_keys=True), file=out)
            if not row["valid"] and not row["faults"]:
                missed.append(row)
    flagged = sum(r["valid"] and bool(r["faults"]) for r in rows)
    print(len(rows), "mutations;", len(missed), "invalid but clear;", flagged, "valid but flagged")
    if flagged or fingerprint(missed) != MISSED:
        raise ValueError("New or recovered discrepancies. Review the per-part report.")
    return int(args.strict and bool(missed))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ["transitional", "packaging", "report"]:
        parser.add_argument(key, type=Path)
    parser.add_argument("--strict", action="store_true")
    with TemporaryDirectory() as folder:
        raise SystemExit(run(parser.parse_args(), Path(folder)))
