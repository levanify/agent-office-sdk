# S05 · Refuse unsafe shifts in imported worksheets

An imported workbook may contain opaque references to cells anywhere in the file. Before a structural edit, identify each unsupported relationship or worksheet extension and refuse the operation with `unsupported` and a message naming the part. Detect a worksheet extension by the URI on its own `ext` element. The spreadsheet XML shape allows the URI to be absent. A missing identifier or one found only in a descendant cannot establish that it is safe to move cells. Identify an unnamed extension by the worksheet path and extension list.

Import small spreadsheet packages through the SDK, save and reopen them, and exercise row and column insertion, deletion and movement, single-cell shifts, moving cells, sheet rename and sheet deletion. Check slicers, form controls, imported pivot tables, newer charts and unknown extensions. An unsafe edit must roll back earlier writes in its batch without a revision or saved-byte change. Unrelated ordinary cell writes must remain possible. Whitespace in a list of recognized extensions must not block a safe shift.

These are local engine and package tests for S05 and the CMD-SPREADSHEET-INSERT-ROWS guard. They do not supply an Excel judgment about rendered or recalculated output.

## Evidence for the original capability review

The four earlier S05 titles cover row height, filled extent and pivot refresh. The spreadsheet refusal matrix in `packages/sheet/src/changing/every-edit.test.ts` exercises the shift guard under S02, S03, S04, S09 and S20. Its `unknown` fixture supplies a preclassified part. The cases in `packages/sheet/src/file/unsafe-shifts.test.ts` exercise identification from XLSX bytes as well.

At `801e3207` an attempted batch with a write and row insertion committed revision 2 despite an unnamed extension in another sheet referencing Data!A1. At `ed40f29e` separate missing-URI and nested-URI cases both failed and three controls passed. Both reproductions passed the package shape checker. The previous text search skipped an absent URI and accepted a recognized URI from a descendant.

At `7196566e` both variants refused the edits and identified `xl/worksheets/sheet2.xml#extLst`. Seven fixture variants each checked 14 structural edits with an earlier write in the same batch. All 98 attempts preserved the revision and the saved bytes. A separate recognized extension allowed a row insertion and moved the expected cell value. The slicer, pivot, form control and chart packages exercise the relationships and relevant XML parts only. They are synthetic fixtures, with no claim of native Office validation.

The six focused suites passed 445 tests and 6,293 assertions. Strict engine and server types, lint and formatting passed. The expanded command remains partial. The separate document named-style registration review still applies to this checkout.

```bash
bun run test packages/sheet/src/file/unsafe-shifts.test.ts \
  packages/sheet/src/file/whole-file.test.ts \
  packages/sheet/src/file/features.test.ts \
  packages/sheet/src/file/children-in-each-place.test.ts \
  packages/sheet/src/file/read-cells.test.ts \
  packages/sheet/src/changing/every-edit.test.ts
```
