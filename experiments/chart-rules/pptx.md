# PPTX chart checks against ECMA-376 and Office

Test contract for H01, H06, H07, H08 and H14, supporting SL-32. This audit makes no new capability or release claim.

1. Start with synthetic charts created through the deck API. After an export, a title edit and another export, the chart must still open, match the requested family, refer to its workbook and report its original data.
2. Check axis references against both the XML type and the Office constraints. Respect the difference between an unsigned integer, the narrower Office range and a reference to an actual axis. Change a definition and its references together for a valid control. Break just the reference for a negative control.
3. Equivalent Boolean spellings on a label must have the same visible effect. A present element with a defaulted attribute is distinct from an absent element. Check explicit off and on cases too, so ignoring the setting cannot pass.
4. In the offline comparison, validate clean exports before generating mutations. Start each change from an unmodified seed. Identify it by chart family, location and operation. Each case must have a verdict from both the official schema and the SDK. A missing answer, lost case or failed process must fail the run.
5. Keep differences between schema acceptance and SDK diagnostics separate from drawing errors. Generic package checks can find broken references that a schema allows. A schema can reject markup outside the scope of those checks. Neither proves visual fidelity.

## Sources

- ECMA-376 fifth edition, Part 1 §§21.2.2.9, 21.2.2.31, 21.2.2.40, 21.2.2.121, 21.2.2.179, 21.2.2.188 and 21.2.2.189, and Annex A.5.1. Use the Part 4 Transitional schemas for these exports and Part 2 for package content types and relationships.
- MS-OI29500 (2026-05-19) §§2.1.1432 and 2.1.1446 restrict axis IDs to 2147483647 and require matching axes. §2.1.1504 concerns trendline labels. The number-format test uses a point label.

All examples are invented. Keep the standards, sample decks, fonts and generated output outside the contribution.

## Run the portable checks

From the repository root, after the normal frozen install with Bun 1.5.0, run

```sh
bun run test --workers=1 packages/checks/src/charts/office-axis-ids.test.ts \
  packages/checks/src/charts/office-label-flags.test.ts \
  packages/checks/src/charts/office-pptx-cycle.test.ts
```

CI runs these three files. The five tests batch 2,261 axis cases, 25 flag cases and 27 create/edit cycles. The axis cases use 21 families, two ID ranges and two declaration orders. That gives 84 good charts. Each of 136 reference or definition sites per configuration receives four bad values, giving 2,176 negative cases. Each check requires the right diagnostic on the right part. One final case crosses the Office limit with matching references.

All five tests require zero discrepancies. The linked combo must report all three out-of-range axis ID occurrences at 2147483648. The 25 label and legend inputs include the eight variants originally affected by #45. Use the repository runner above for isolation and a 30-second timeout per test. For a direct replay on a slower host, increase the timeout explicitly.

```sh
bun test --timeout=120000 packages/checks/src/charts/office-axis-ids.test.ts \
  packages/checks/src/charts/office-label-flags.test.ts
```

## Compare the official schemas offline

This opt-in check needs Python 3.10+ and lxml (tested with 6.2.1). Provide the two original, unmodified **inner** ZIPs from [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/). Use the December 2016 Part 4 and December 2021 Part 2 fifth editions. Set PART4 and PART2 to the extracted directories. The code checks both archive digests. No downloads or private samples are used.

```sh
python3 -B experiments/chart-rules/test_schema_cases.py
work=$(mktemp -d)
OFFICE_OOXML_OUTPUT="$work/decks" bun run test packages/checks/src/charts/office-pptx-cycle.test.ts
python3 -B experiments/chart-rules/compare.py "$work/decks" \
  "$PART4/OfficeOpenXML-XMLSchema-Transitional.zip" \
  "$PART2/OpenPackagingConventions-XMLSchema.zip" "$work/report.jsonl"
```

Use a new absolute output directory and report path. Keep the temporary folder only while reviewing. The repository's optional Microsoft validator can also check the 54 exports with `bun packages/checks/run/valid.mjs "$work/decks"` when the local validator image is installed.

The comparator checks required package parts and the expected namespaces of presentation, slide, layout, master, content-type and relationship roots before schema validation. It expects one slide per generated deck and validates classic chart XML. It selects the fallback of the three newer chart families. Their ChartEx payloads are outside the ECMA schema matrix. Only the 24 original classic chart parts are mutated. Each trial starts from its original, and the generator restores the tree and checks for leakage. Attribute generation uses unambiguous chart element types, direct declarations, enumeration values, Boolean forms and unsigned integer boundaries. Structural trials remove, duplicate or exchange adjacent elements. The generator excludes extension payloads and deduplicates identical XML within a family.

Each JSON line gives the seed, XPath, operation, XSD validity and SDK diagnostics. The SDK reads, writes and checks every mutated part in its original package. A hash covers the sorted case IDs, schema verdicts and drawing-comparison inventory. Review differences in the IDs before updating the hash for intentional changes. An interrupted report is incomplete. Always check the exit code.

## Interpreting the baseline

| Classic chart parts | SDK clear | SDK flagged |
|---|---:|---:|
| XSD accepts | 7,357 | 1,476 |
| XSD rejects | 1,211 | 8,408 |

These 18,452 judgments include 1,512 attribute omissions where agreement is enforced. Other disagreements are diagnostic. For instance, a chart can pass XSD while pointing to a missing axis. An invalid Boolean can pass the SDK's limited checks. Treat each difference as a lead.

The comparison requires identical drawing instructions for 718 equivalent Boolean changes. These include 41 omissions of an enabled `sourceLinked` on `c:numFmt`. The default comes from Part 1 §21.2.2.121, which specifies it in prose. For `c:showPercent` see Part 1 §21.2.2.187 and MS-OI29500 §2.1.1551. The doughnut must retain 44% and the line chart must retain both series names when `val` is omitted or spelled `true`.

Comparing drawing instructions checks consistency. Full Strict OOXML, arbitrary markup compatibility processing, Word and Excel application behavior, and native PowerPoint rendering remain outside this audit. No schemas, generated decks or rendered images are included.
