"""Run an offline SDK comparison, or propose fresh Mac references in a new directory."""

import argparse
import json
import subprocess
from pathlib import Path

import pymupdf

from fixtures import DECKS, HERE, build
from gallery import report
from reference import capture, compare_slide, digest, require_reference
from regression import changed, lines, signatures


def compare(deck, file, ref, fresh):
    folder = file.parent
    require_reference(ref, digest(file), DECKS[deck])
    diagnostics = json.loads((folder / "diagnostics.json").read_text())
    if len(diagnostics["png"]) != DECKS[deck]:
        raise ValueError("Incomplete PNG export")
    pages = []
    with pymupdf.open(folder / "sdk.pdf") as sdk:
        if len(sdk) != DECKS[deck]:
            raise ValueError("Incomplete SDK PDF")
        native = pymupdf.open(folder / "native.pdf") if fresh else None
        try:
            for i, page in enumerate(sdk, 1):
                row = compare_slide(
                    deck, i, ref["pages"][i - 1], page, folder, native[i - 1] if fresh else None
                )
                row["warnings"] = diagnostics["png"][i - 1]
                row["png_sha256"] = digest(folder / f"sdk-{i}.png")
                row["passed"] = not (row["words"] or row["pdf"] or row["png"])
                pages.append(row)
        finally:
            if native is not None:
                native.close()
    return {
        "pages": pages,
        "pdf_sha256": digest(folder / "sdk.pdf"),
        "diagnostics": diagnostics,
        "reference": {k: v for k, v in ref.items() if k != "pages"},
    }


def run(output, directory):
    output.mkdir(parents=True, exist_ok=False)
    files = {}
    refs = {}
    if directory is None:
        refs = json.loads((HERE / "powerpoint.json").read_text())
        if set(refs) != set(DECKS):
            raise ValueError("Unexpected reference inventory")
    for name, count in DECKS.items():
        file, sha = build(name, output / name)
        files[name] = file
        if directory is not None:
            refs[name] = capture(name, file, directory)
        require_reference(refs[name], sha, count)
    if directory is not None:
        (output / "proposal.json").write_text(lines(refs))
        prior = HERE / "powerpoint.json"
        if prior.is_file():
            approved = json.loads(prior.read_text())
            for deck, native in refs.items():
                before = approved.get(deck, {})
                for field in ("sha256", "build", "macOS", "fonts", "pages"):
                    if before.get(field) != native[field]:
                        print("Native reference differs", deck, field)
    subprocess.run(
        ["bun", "--no-env-file", "--no-install", HERE / "render.mjs", *files.values()],
        check=True,
        cwd=HERE,
        timeout=180,
    )
    data = {name: compare(name, file, refs[name], directory is not None) for name, file in files.items()}
    (output / "results.json").write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n")
    (output / "observed.json").write_text(lines(signatures(data)))
    report(output, data)
    return data


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path, help="New output directory")
    parser.add_argument(
        "--powerpoint", type=Path, help="Existing writable Mac folder for PowerPoint exports"
    )
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument(
        "--regression", action="store_true", help="Check for changes to the reviewed failure list"
    )
    modes.add_argument("--review", action="store_true", help="Allow completed comparisons with differences")
    args = parser.parse_args()
    capture_dir = args.powerpoint.resolve(strict=True) if args.powerpoint else None
    if args.regression and capture_dir is not None:
        parser.error("Regression runs must use the checked-in references")
    data = run(args.output.resolve(), capture_dir)
    failed = False
    for name, result in data.items():
        pages = result["pages"]
        bad = [p["page"] for p in pages if not p["passed"]]
        faults = len(result["diagnostics"]["faults"])
        print(
            name,
            "slides",
            len(pages),
            "chart words",
            sum(p["anchors"] for p in pages),
            "marks per format",
            sum(p["probes"] for p in pages),
            "different slides",
            bad,
            "package faults",
            faults,
        )
        if bad or faults:
            failed = True
    print("Against PowerPoint", "differences found" if failed else "PDF words and selected marks match")
    print("Review PNG text visually", args.output.resolve() / "index.html")
    if args.regression:
        differences = changed(data, json.loads((HERE / "known.json").read_text()))
        if differences:
            print("Changed checks", *differences)
        else:
            print("Matches the recorded discrepancy list")
        return int(bool(differences))
    return int(failed and not args.review)


if __name__ == "__main__":
    raise SystemExit(main())
