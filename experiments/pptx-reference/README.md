# PowerPoint reference lab for financial charts

An offline experiment for #38. Build three synthetic editable decks, export each through AgentOffice and compare the results with measurements taken from Microsoft PowerPoint. The renderer, release gates and CI stay unchanged.

## Reproduce

Use a clean checkout with Bun 1.5.0 and Python 3.13.5. Run these commands from the repository root. The Python tools are optional local dependencies for this experiment. Review their licences before redistribution.

```sh
bun install --frozen-lockfile
lab=experiments/pptx-reference
work=$(mktemp -d)
python3 -m venv "$work/venv"
py="$work/venv/bin/python"
"$py" -m pip install -r "$lab/requirements.txt"
"$py" -B "$lab/test_reference.py"
"$py" -B "$lab/lab.py" "$work/run" --regression
```

Open `$work/run/index.html` locally. The portable report puts the two SDK exports side by side. The PowerPoint measurements are in `powerpoint.json`. No PowerPoint installation or network connection is needed after setup.

- **No flag** requires zero discrepancies in the checked words and marks and no package faults. Expect exit 1 on the starting revision.
- **--regression** requires the reviewed differences in `known.json` exactly. A new difference, a recovery or a changed diagnostic requires investigation. Compare `observed.json` with `known.json`. Exit 0 means the discrepancy list is unchanged. It does not certify fidelity.
- **--review** writes the results even when checks differ and allows those differences. Broken runs still fail.

Use a new output directory for each run. Read `results.json` for each unmatched word, its region and coordinates, missing marks per format, warnings and hashes. Unexpected words in the regression list are recorded to 0.1 pt. Different font or platform metrics can trigger a review.

## Capture new references on macOS

Save other work and close unrelated presentations first. Use a licensed desktop PowerPoint session and a dedicated, existing folder PowerPoint may write to. macOS may prompt for automation or folder access. Never point this at customer material.

```sh
mkdir "$work/capture"
"$py" -B "$lab/lab.py" "$work/native" --powerpoint "$work/capture" --review
open "$work/native/index.html"
```

This mode exports each generated deck twice through PowerPoint using temporary filenames. It closes only the presentation it opened. If an automation timeout leaves a synthetic deck open, close it without saving. A failed or incomplete export must be rerun in a fresh directory.

The gallery pairs PowerPoint with the SDK PNG. Expand the comparison for the SDK PDF and changed pixels. A new `proposal.json` records the deck SHA-256, PowerPoint build, macOS version, fonts, both PDF hashes, words and rendered slide hashes. PowerPoint PDF metadata can change between runs. Both captures must have identical measured words, fonts and raster hashes. A different build, font list, source or page measurement is reported against the stored reference.

Review the source and native pictures first. Diff the proposal against the stored manifest and explain any changes. Keep reference updates separate from renderer changes and have another reviewer approve them. Neither mode overwrites checked-in data. A fix should retire only the affected entries in `known.json`. Do not widen thresholds to accept an SDK result.

## What the checks see

| Deck | Question | Relevant reports |
|---|---|---|
| exhibits | Do seven debt totals, a shortfall bracket, ten bridge values, nine connectors and four price-event leaders survive? Do eight valuation rows retain both prices and three guides? Are both directions of peer uncertainty drawn? | #44, #47, #48, #49 |
| labels | Does one changed attribute alter a point value, workbook number format, category, series or doughnut percentage? Each page compares 1, true, a defaulted attribute on a present element and explicit false. | #45 |
| stress | Does the fitted multiple extend to both endpoints with the equation and R²? Do signed sales stacks and a secondary margin scale line up? Does a logarithmic debt axis display millions? | #39, #46 |

- Compare exact PDF words within 28 chart regions. Each word needs a distinct match within 5 pt of its centre on the 960 × 540 pt slide. Five points allows roughly half a small label's height. The nearest repeated word in one reference region is over 24 pt away. Preserve signs, units and punctuation. A word outside tolerance appears as missing and unexpected. This can also reflect PDF tokenization.
- Check 131 selected marks separately in each SDK output. `probes.py` names the colour, sampled regions and minimum area in square points. Composite PNGs on white before measuring. White percentage labels require both white ink and teal ring pixels in the same sample. Some checks sample multiple locations along a line. Sampling cannot exclude extra marks, clipping or overlap elsewhere. Review PNG text visually. This is not OCR.
- Red pixels in the native report show a change of more than 40 levels in any RGB channel at 1440 × 810. Pixel differences are for inspection only. They respond to font and antialiasing differences.
- `test_reference.py` shifts each reference word independently, tests duplicates and sign changes, and verifies that the four inputs on each label slide differ in only the intended chart attribute. The decks have embedded workbooks. No external refresh, recalculation or arbitrary input is tested.

The starting run on fbc77b8 found differences on 11 of 13 deliberately challenging slides. After #50, the first four label slides matched and 7 slides still differed. The Boolean and defaulted doughnut labels now show 44%, with the same position offset as the numeric control.

With #55 the maturity wall and cash bridge also match. The SDK draws the liquidity limit, shortfall bracket, seven totals, ten cash-flow figures, nine connectors and conversion bracket. The annotations are literal drawings and do not recalculate when the data changes. Five slides still need review for price-event leaders, valuation ranges, peer intervals, doughnut positions and the fitted line. This targeted sample gives no estimate of the overall renderer failure rate.

## Optional XML checks

The XML checks use the [chart schema generator](../chart-rules/pptx.md) and SDK from this checkout. Supply the original ECMA-376 fifth edition inner ZIPs listed there. The command verifies the three deck hashes against `powerpoint.json` and checks 26 additional chart element names. It can run without rendering the decks.

```sh
PYTHONPATH=experiments/chart-rules "$py" -B "$lab/part_checks.py" \
  "$PART4/OfficeOpenXML-XMLSchema-Transitional.zip" \
  "$PART2/OpenPackagingConventions-XMLSchema.zip" "$work/parts.jsonl"
```

All 28 chart parts must pass the Transitional chart schema before mutation. The 494 selected cases cover elements such as trendline parameters, error bars, log scales, display units and chart drawings. Each row identifies a deck, part, XPath and single edit. The SDK checks the package with that edit in place. These cases do not draw 494 slides.

The starting result was 199 schema-valid cases without diagnostics, 262 invalid cases diagnosed and 33 invalid cases missed. The command checks the exact input inventory, schema verdicts and missed IDs. Add `--strict` to require zero misses. Review the JSON lines before changing either fingerprint. Schema disagreement measures validation coverage, independently of PowerPoint appearance.
