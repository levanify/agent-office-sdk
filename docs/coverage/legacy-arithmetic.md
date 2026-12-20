# N22 · Calculation generation on import

FN-SIN and FN-COS must retain the quarter-turn residuals of the version 12 spreadsheet calculator when reading and recalculating an XLSX using that calculation generation. The independent 47813.xlsx results in Numbers!C92 and B182 correspond to subtraction of a quarter-turn rounded to 64 significand bits. Verify positive and negative turns, zero and recalculation after changing an input. Preserve the full reduction used by new workbooks and keep version 15 literal-text handling specific to that generation.

FN-SUMX2MY2, FN-SUMX2PY2 and FN-SUMXMY2 must produce the version 15 division error when neither array contributes a matched numeric pair. The observed FormulaEvalTestData_Copy.xlsx cells in rows 1336, 1340 and 1344 include blank, text and non-overlapping numeric inputs. A matched zero still counts. Propagate input errors and dimension mismatches. Keep positional alignment and the current result for new workbooks.

The file's calculation metadata is the only source of this behavior. Never branch on filenames or substitute cached answers. Preserve the generation on snapshot, ordinary XLSX and clean XLSX reopen. These are deterministic read and recalculation rules for existing authorized workbooks and must not modify access or history. Use bounded argument reduction and the existing pair traversal without an additional range scan.
