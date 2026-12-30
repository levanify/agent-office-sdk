# Which broken charts does the official schema notice?

A small test, run on 18 December 2026. It is evidence for the plan, not product code.

```bash
python3 -I experiments/chart-rules/check.py
```

It needs macOS, `test-files/`, and the ECMA-376 schemas and Apache POI in `reference/`. It prints counts only.

| Question | Result |
| --- | --- |
| How many charts that Excel saved does the official schema accept? | 7 of 43 |
| How many of seven deliberate breakages does it catch? | 1. Another is no longer XML, so any reader refuses it. 5 are missed |

**Why real charts fail.** Excel writes `showDLblsOverMax` after the extension list. The schema says it comes before.

**Files it could not open.** 23 of the public spreadsheets: 21 are not zip files at all, mostly broken on purpose by their makers, and 2 have no normal list of contents. The script lists them at the end.

**It finds charts by each file's own list of contents,** and not by their names. It stops if it finds none where there should be some.

Every chart must get a clear answer, or the script stops. It first removes the schema on purpose and confirms that it then fails. A check that could not run must never look like a pass.

**What this does not show.** One public chart was broken, so other kinds may behave differently. It also does not show whether Office would repair each broken chart. Some, such as a series with no values, may be harmless. Opening them in real Office is part of unit 0.4.

[Run the synthetic PPTX chart conformance suite](pptx.md) for current exports and reproducible schema comparisons.
