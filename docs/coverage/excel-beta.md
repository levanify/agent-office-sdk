# N05 Excel comparisons for the second beta

The starting revision is `b0078251c9b112b32cfa6cfd46cf2e6b4c048ec9`. Keep the [existing N05 cases](n05-calculations.md), reference answers, comparison thresholds and native receipts.

## FN-DGET · field names in comparison criteria

The original Apache POI DGet.xls caches place #NAME? in the standalone criteria cells H47, I47 and J47. The formula tokens reference names 2, 1 and 3. Those names have zero-length definitions and correspond to the database headings glasses, age and size. The comparisons are `glasses=TRUE`, `age<7` and `size/7=10`. The corresponding DGET formulas in B47–B49 return the uniquely matching records Scrooge, Huey and Donald. The converted XLSX replaced all three operands with literal #NAME? errors.

For a comparison under a blank or unmatched criteria heading, resolve an unqualified, otherwise undefined field name against the current database row. Require a unique matching heading, ignoring letter case. Retain the ordinary value of the criterion on the worksheet. Keep recognized criteria headings on their existing value comparison path. Do not infer a name from an error, substitute an ambiguous field or override a workbook or sheet name. Continue to reject unsupported expressions.

Test Boolean, numeric and arithmetic comparisons, including a row with nonnumeric input. Combine fields and shifted references. Recalculate when a source cell, field heading or comparison changes. Retain the formula text, independent criterion errors and cached results in an XLSX file across edits and another save. Compare a disposable in-memory copy of the converted public workbook with the original three operands restored against its original binary results. The converted workbook with missing names remains a separate hold.

## Other comparison holds

- FN-CONCAT and FN-TEXTJOIN exceed the length limit at 32,768 characters. The stored Mac diagnostics return ERROR.TYPE 14 for the joined result. The engine returns 3. Both protected CONCAT case tables require #VALUE!, and the retained TEXTJOIN separator tests also require #VALUE!. An oversized REPT argument and propagated division and missing-value errors agree with the diagnostic. No verified separate mode reconciles the overflow answers.
- N09 and N05 also have a separate persistence gap. With `A1=CONCAT("x",FILTER({1,2},{FALSE,FALSE}))`, `B1=TEXTJOIN(",",TRUE,A1,"b")` and `C1=ERROR.TYPE(A1)`, the calculated results are #CALC!, #CALC! and 14. The XLSX caches reopen as #VALUE!, #VALUE! and 14 before recalculation. The writer emits the compatibility value without a rich error record. Repair requires a new native XLSX-SPILL-ERROR capture because its current receipt binds the shared writer files to `deb1e4e7`. Preserve that receipt and all five comparisons.
- FN-XIRR has a protected 10% true-root case for a leading zero. The stored Excel rate near zero leaves almost ten units unpaid. FN-TREND has a protected zero for the second fitted square where Excel saved approximately −1.78 × 10⁻¹⁴. For two extreme unit changes the stored Excel result is the sample mean and the engine returns the coordinate on the fitted identity line. Keep these decisions open.

### FN-DGET verification

The [red test](evidence/fn-dget-337b5bd4-red.json) showed three #VALUE! results with preserved operands. After the change all 25 tests across six focused files passed with 564 assertions. In the disposable copy the three criteria again yielded Scrooge, Huey and Donald and retained those values through XLSX export and import. The original public replay still has four unexplained results among 163 DGet.xls cells. Rows 47–49 lack operands in the conversion. Row 41 needs an independent double-tilde reference decision. The 68 compared testRVA.xls cells had no unexplained results.
