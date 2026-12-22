# SH-74 · Import an Excel 97–2003 workbook

Use the existing workbook import and file creation boundaries for
files named with the XLS extension. Convert the Workbook stream of
an OLE compound file into the editable modern workbook model. Keep
the original upload separate from the new XLSX export.

Check stream identity, sector and mini-sector chains, record lengths,
BIFF8 version, offsets, dimensions, sheet identity and protection.
Refuse damaged, encrypted, protected or earlier-format workbooks with
a specific explanation. Never load external sources or run scripts.
Keep worksheet order, visibility, names, date system, numeric formats,
literal cells, errors, booleans, continued text and saved answers.
Bound input bytes, populated cells and expanded characters.

Translate supported formula tokens to live spreadsheet expressions.
Cover anchored references, operators, areas, SUM, IF, text functions,
DGET and unresolved field names in criteria. Show omitted formatting,
objects and other fidelity losses. For unsupported tokens, preserve a
saved literal instead and identify which token was unsupported. Refuse
conversion if that would leave an answer unknown. Limit diagnostic
volume without including user data. Verify recomputation, edit, undo,
redo and another edit after XLSX reopening. Compare retained files
read-only with the independent cached results used by the test suite.
Keep native application and release qualification separate.

## SH-74 focused evidence

Specification c9093a2df preceded the five failing public SDK cases at
154f6f277. Implementation 84745ea18 passed those five, the four ODS
regressions, focused lint, formatting and engine and server types.

The retained Apache POI files were read in memory only. For each
formula coordinate from the test-only oldWorkbook reader, compare
the public SDK result by sheet name, row and column with Object.is.
Repeat after ordinary XLSX export and import, then force recalculation
and count exact answers among the remaining live formulas separately.

| Workbook | Original caches | Import matches | XLSX matches | Live | Live exact after recalculation |
| --- | ---: | ---: | ---: | ---: | ---: |
| SimpleWithFormula.xls | 1 | 1 | 1 | 1 | 1 |
| IfFormulaTest.xls | 2 | 2 | 2 | 2 | 2 |
| FormulaEvalTestData.xls | 1416 | 1416 | 1416 | 899 | 888 |
| DGet.xls | 163 | 163 | 163 | 163 | 163 |
| testRVA.xls | 87 | 87 | 87 | 31 | 30 |
| StringFormulas.xls | 1 | 1 | 1 | 1 | 1 |

The 573 static answers need further token, shared and array formula
coverage. Forced recalculation in FormulaEvalTestData differed for
AVEDEV twice, DOLLAR six times, SUMPRODUCT, VALUE and FV (absolute
difference 0.0001220703125). In testRVA, VLOOKUP over PI differed.
These comparisons use the retained cache, including a workbook with
unidentified saving application. They do not establish Excel parity.
No protected corpus, thresholds or earlier comparison changed.

The first reader supports standard BIFF8 worksheets. Earlier BIFF,
complex names, embedded sheet streams, exact visual fidelity, native
Office comparison and full release checks remain open.
