# Audit of sixteen Sheets features before version 1

Written on 23 December 2026 at `f6fa904f8`, before any product change on this branch. It compares each row with its specification, its evidence in [claims.json](claims.json) and the notes in [progress.csv](progress.csv).

## How it was checked

- 983 public workbooks from the local reference collections were opened, given a new sheet with a formula, saved in every offered format and reopened: 423 XLS, 496 XLSX and 64 XLSM, XLTX, XLTM, XLAM and ODS files. Nothing threw. The files are not in the repository.
- LibreOffice read 65 of these files before and after our conversion, and the cells were compared. This is an independent reader and does not stand in for Excel.
- The 14 private models were opened and saved with the [round trip check](../../packages/checks/run/round-trip.mjs). Every value, formula, style, name and other checked part came back. Only counts were recorded.
- Existing cases and code were read for the surfaces without evidence.

## What is really missing

Ordered by what a person could lose.

| ID | Defect or missing behaviour | Consequence |
| --- | --- | --- |
| SH-74 | Cells that some programs store as record types 0x206 and 0x406 are skipped | Values disappear on import without a word |
| SH-45, SH-74, SH-75, SH-79 | The iteration settings are not written to or read from XLS and ODS | A circular model that works becomes a circular reference error |
| SH-73 | An untouched workbook with a scrolled frozen pane, or with folded columns after storage, is rewritten on download | The original scroll position, the exact file and a signature are lost although nobody edited |
| SH-75, SH-79 | A sheet name that our own reader refuses is written unchecked | The copy cannot be opened again |
| SH-74 | 22 files with a chart on a sheet, 7 with a chart tab, 17 whose last sector is cut short and 6 that also hold an older copy are refused | Ordinary older workbooks cannot be opened |
| SH-50 | A pivot with date groups or subtotal order has no native form | The whole workbook cannot be downloaded for Excel except as numbers |
| SH-75 | Formats that depend on the region are referred to by number only | A dollar amount can lose its format, or show another currency, elsewhere |
| SH-74 | Every binary operation gets brackets of its own, also where the file has them | Formulas collect more brackets on each exchange |
| SH-79 | 28 functions are translated. Others are frozen, with a notice. Number formats other than dates are dropped | Percentages and amounts lose their look, and lookups and finance functions stop calculating |
| SH-83 | The editor has no way to run a report | Only code can run one |

## Row by row

| ID | Works, but no case says so | Notes of the row that stay open |
| --- | --- | --- |
| SH-22 | Personal filters on an imported table | Richer editor criteria. The account store that the note asks for exists |
| SH-40 | Roles and tenant isolation for the redraw command and the formulas | Native recalculation and large matrices |
| SH-41 | A repeated request replaces the region once | Native legacy formulas and large regions. Permission changes during an edit need a case |
| SH-45 | Undo, redo, retry, reopening and simultaneous edits of the settings and the cycle in XLSX | Alternate roots against desktop Excel |
| SH-50 | Drilling after a reopened snapshot | Refresh in Excel |
| SH-63 | Edits beside a selection survive undo, redo, a restart and a download. A selection is temporary by design and never enters a file | Chart refresh across changes and revised delegation |
| SH-67 | A recovered edit is in the next download, also in an imported workbook | None beyond the native checks |
| SH-68 | An imported value has no invented author, and a download carries no history | Grouping related changes. Aligning documents written independently does not concern one cell |
| SH-73, SH-77 | Undo, redo, malformed packages and edits by others during a download | Pivots saved by Excel, a macro project opened in Excel |
| SH-74, SH-75, SH-76, SH-79 | Two people edit an imported file while others download it | Formatting other than number formats is left out with a notice, in both directions |
| SH-80 | A repeated export, a bad address and an edit during the export | Tolerances against native PDF files |
| SH-83 | Import, export and redo of a report | A recipe store, scheduling and remote control belong to the shared job provider |

XLSB (SH-78) belongs to another stream and is outside this audit.

## Surfaces that do not apply

- **SH-63 import and export.** A selection has no form in a file. The cases check instead that an imported workbook can be shared and that a download holds the edits and no trace of a selection.
- **SH-68 import and export.** Office files hold no authors for single cells. The cases check that none are invented on import and none are given away on download.

## Order of work

1. Losing or damaging a workbook: SH-73, SH-77, then SH-74, SH-75, SH-79 and SH-45.
2. The Excel copy of a grouped pivot: SH-50.
3. Service and client cases for SH-40, SH-41, SH-45, SH-73 to SH-77, SH-79 and SH-80.
4. Reports, sessions, recovery, provenance and filters: SH-83, SH-63, SH-67, SH-68 and SH-22.

## State on 23 December 2026

The tables above describe the start. Every defect in the first table is repaired, and the editor has a report form. The rows stay partial.

A comparison with LibreOffice covered the OpenDocument part. It worked out 13,357 formulas that we exported, without our stored results. 11,496 answers were the same. The other 1,861 were sorted by cause:

| Cause | Formulas |
| --- | --- |
| Both give an error and name it differently | 957 |
| Day counts of bonds and bills | 368 |
| Only LibreOffice gives an error | 200 |
| Other values: dates before March 1900, currency signs, lookups in empty columns, extreme inputs | 145 |
| TRUE and FALSE counted as numbers | 98 |
| Only we give an error | 90 |
| Shown differently | 3 |

Where such a formula depends on no cell, sheet name or clock and the calculator holds an answer for it, our answer is the held one, the day counts included. Formulas with references were read by group, not proven one by one against Excel.

LibreOffice shows 141 of 148 public number formats the same from our ODS file as from our XLSX file. The other seven differ in the width of the hour, in the rounding of a second, in one amount that only the ODS copy shows as an amount, and in two formats that ask for Chinese or Arabic numerals. Those numerals are lost in ODS, and our own display does not have them either. A format without an equal in ODS is dropped with a notice.

Excel for Mac 16.118 corrected us in several places. It answered 3,864 formulas with different argument counts, and 443 of 481 functions agreed with us at once. Its answers now decide which formulas a copy may hold, and the answers for February 1900, mixed units, complex powers, large angles and LET. The kinds of numbers where we differ on purpose are in the known gaps.

Not checked in this stream: speed, and in Excel frozen panes, the accounting format and hidden parts of an ODS copy.
