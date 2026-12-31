import { setCellWatch } from './edits/calculation/set-cell-watch.ts'
export type { FunctionImport, NamedFunction } from './read/named-functions.ts'
import { atOnce, defineType, neverOver, type EditCommand, type Steps } from '@office/core'
import { WorkbookFactory } from './sdk/workbook-session.ts'
import {
  addComment,
  citeSource,
  deleteComment,
  editComment,
  removeLink,
  removeSource,
  replyToComment,
  resolveComment,
  putMarginBack,
} from '@office/draw'
import { startingToCalculate } from './calculator/start-calculating.ts'
import type { RustExports, RustHost, RustModule } from './calculator/rust-module.ts'
import { settlingFirst } from './changing/settling-first.ts'
import {
  catchUp,
  joinedResults,
  putEarlier,
  putResults,
  settledNow,
  settleWorkbook,
  startFrom,
} from './calculator/settle.ts'
import { moveChartToSheet } from './edits/chart/move-chart-to-sheet.ts'
import { addChart } from './edits/chart/add-chart.ts'
import { setSeries } from './edits/chart/set-series.ts'
import { chartEdits, chartInverses } from './changing/chart-edits.ts'
import { confirmResults } from './edits/calculation/confirm-results.ts'
import { goalSeek } from './edits/calculation/goal-seek.ts'
import { recalculate } from './edits/calculation/recalculate.ts'
import { setArrayFormula } from './edits/calculation/set-array-formula.ts'
import { setCalculation } from './edits/calculation/set-calculation.ts'
import { clearCells } from './edits/cells/clear-cells.ts'
import { copyCells } from './edits/cells/copy-cells.ts'
import { deleteCells } from './edits/cells/delete-cells.ts'
import { fillCells } from './edits/cells/fill-cells.ts'
import { insertCells } from './edits/cells/insert-cells.ts'
import { mergeCells } from './edits/cells/merge-cells.ts'
import { moveCells } from './edits/cells/move-cells.ts'
import { splitText } from './edits/cells/split-text.ts'
import { setCells } from './edits/cells/set-cells.ts'
import { replaceText } from './edits/cells/replace-text.ts'
import { setHyperlink } from './edits/cells/set-hyperlink.ts'
import { setNote } from './edits/cells/set-note.ts'
import { setReferences } from './edits/cells/set-references.ts'
import { deleteColumns } from './edits/columns/delete-columns.ts'
import { insertColumns } from './edits/columns/insert-columns.ts'
import { setConditionalFormats } from './edits/data/set-conditional-formats.ts'
import { setFilter } from './edits/data/set-filter.ts'
import { setInputRule } from './edits/data/set-input-rule.ts'
import { setOutsideLinks } from './edits/data/set-outside-links.ts'
import { setSparkline } from './edits/data/set-sparkline.ts'
import { setScenario } from './edits/data/set-scenario.ts'
import { setSensitivityTable } from './edits/data/set-sensitivity-table.ts'
import { sort } from './edits/data/sort.ts'
import { rename } from './edits/file/rename.ts'
import { setGroup } from './edits/look/set-group.ts'
import { setHidden } from './edits/look/set-hidden.ts'
import { setSize } from './edits/look/set-size.ts'
import { setTextStyle } from './edits/look/set-text-style.ts'
import { recordOperations } from './edits/look/record-operations.ts'
export { captureFormatting, inspectFormatting, type FormattingStep } from './changing/formatting-recipe.ts'
import { setStyle } from './edits/look/set-style.ts'
import { deleteShapes } from './edits/drawings/delete-shapes.ts'
import { addShape } from './edits/drawings/add-shape.ts'
import { addPicture } from './edits/drawings/add-picture.ts'
import { placeOnSheet } from './edits/drawings/place-on-sheet.ts'
import { linkTo } from './edits/margin/link-to.ts'
import { updateLinks } from './edits/margin/update-links.ts'
import { deleteName } from './edits/names/delete-name.ts'
import { setName } from './edits/names/set-name.ts'
import { deleteRows } from './edits/rows/delete-rows.ts'
import { insertRows } from './edits/rows/insert-rows.ts'
import { addSheet } from './edits/sheets/add-sheet.ts'
import { copySheet } from './edits/sheets/copy-sheet.ts'
import { deleteSheet } from './edits/sheets/delete-sheet.ts'
import { moveSheet } from './edits/sheets/move-sheet.ts'
import { protectWorkbook } from './edits/sheets/protect-workbook.ts'
import { rangePolicy } from './edits/sheets/range-policy.ts'
import { spreadsheetSelections } from './read/spreadsheet-selections.ts'
import { authorizeRanges } from './changing/authorize-ranges.ts'
import { protectSheet } from './edits/sheets/protect-sheet.ts'
import { renameSheet } from './edits/sheets/rename-sheet.ts'
import { setPageSetup } from './edits/sheets/set-page-setup.ts'
import { setSheetView } from './edits/sheets/set-sheet-view.ts'
import { removeTable } from './edits/tables/remove-table.ts'
import { setPivot } from './edits/tables/set-pivot.ts'
import { setTable } from './edits/tables/set-table.ts'
import { moveAxes } from './edits/look/move-axes.ts'
import { restoreAxes } from './edits/undo/restore-axes.ts'
import { putBack } from './edits/undo/put-back.ts'
import { cameBackTo } from './returned/came-back.ts'
import { emptyWorkbook } from './file/empty-workbook.ts'
import { tallyCells } from './file/tally-cells.ts'
import { openingSnapshot, openSnapshot, saveSnapshot } from './file/snapshot.ts'
import type { Workbook } from './model/open-workbook.ts'
import type { WorkbookReader } from './model/workbook.ts'

const registered = () => [
  confirmResults,
  goalSeek,
  setCellWatch,
  recalculate,
  setArrayFormula,
  setCalculation,
  setConditionalFormats,
  setInputRule,
  setOutsideLinks,
  setScenario,
  setSparkline,
  setSensitivityTable,
  clearCells,
  copyCells,
  deleteCells,
  fillCells,
  insertCells,
  mergeCells,
  moveCells,
  setCells,
  splitText,
  replaceText,
  setHyperlink,
  setNote,
  setReferences,
  deleteColumns,
  insertColumns,
  setFilter,
  sort,
  rename,
  setGroup,
  setHidden,
  setSize,
  setStyle,
  recordOperations,
  setTextStyle,
  moveAxes,
  linkTo,
  updateLinks,
  deleteName,
  setName,
  deleteRows,
  insertRows,
  addSheet,
  copySheet,
  deleteSheet,
  moveSheet,
  protectWorkbook,
  protectSheet,
  rangePolicy,
  renameSheet,
  setPageSetup,
  setSheetView,
  removeTable,
  setTable,
  setPivot,
  addComment,
  replyToComment,
  editComment,
  resolveComment,
  deleteComment,
  removeLink,
  citeSource,
  removeSource,
  moveChartToSheet,
  ...chartEdits(addChart, setSeries),
  deleteShapes,
  placeOnSheet,
  addPicture,
  addShape,
]
export type WorkbookEdit = EditCommand<ReturnType<typeof registered>[number]>
const openingWith = (engine?: RustModule) =>
  function* (snapshot: Uint8Array, isOver = neverOver): Steps<Workbook> {
    const book = yield* openingSnapshot(snapshot)
    yield* startingToCalculate(book, isOver, engine)
    return book
  }
export const sheet = defineType<WorkbookReader, Workbook>()({
  name: 'spreadsheet',
  inverses: [putBack, restoreAxes, putMarginBack, ...chartInverses()],
  edits: registered(),
  restrictions: (book) =>
    book.sheets.flatMap(({ id, parts }) => parts.rangePolicies?.map((rule) => ({ id, rule })) ?? []),
  authorize: authorizeRanges,
  selections: spreadsheetSelections,
  checkpoint: (book) => book.checkpoint(),
  empty: (title) => saveSnapshot(emptyWorkbook(title)),
  open: (snapshot) => atOnce(openingWith()(snapshot)),
  opening: openingWith(),
  save: saveSnapshot,
  begin: (book, edits) => {
    book.takeAsked()
    catchUp(book)
    if (edits === 'said') book.beginBatch()
  },
  close: (book) => {
    book.close()
  },
  overlaps: (book, a, b) => book.overlaps(a, b),
  settle: (book, context) => settleWorkbook(book, { ...context, fresh: book.takeAsked() ?? context.fresh }),
  putResults,
  startFrom,
  midway: { behind: (book) => !settledNow(book), joined: joinedResults, putEarlier, settlingFirst },
})
export const sheetWith = (engine: RustModule): typeof sheet => ({
  ...sheet,
  open: (snapshot) => atOnce(openingWith(engine)(snapshot)),
  opening: openingWith(engine),
})
export const cameBack = cameBackTo(sheet)
export { cellsWritten } from './changing/cells-written.ts'
export { halvesOf } from './changing/halves.ts'
export { whatIsLeft } from './changing/what-is-left.ts'
export { contentIn } from './read/content-in.ts'
export { emptyWorkbook, openSnapshot, saveSnapshot, tallyCells }
export { chartsRead, chartsWritten } from './changing/book-charts.ts'
export { readWorkbook, workbookFrom, type OpenedWorkbook, type ReadOptions } from './file/read-workbook.ts'
export { leaveAsXls } from './file/write-xls.ts'
export { leaveAsXlsb } from './file/write-xlsb.ts'
export { leaveAsOds } from './file/write-ods.ts'
export { arrive, leaveAsCsv, leaveAsOffice, officeEndings, type Arrived, type Left } from './file/office-file.ts'
export { pagesAt } from './read/shown-pages.ts'
export { writeWorkbook, type HowToWrite, type Written } from './file/write-workbook.ts'
export { Workbook } from './model/open-workbook.ts'
export type { SheetReader, WorkbookReader } from './model/workbook.ts'
export { Merges, SheetMetrics } from './layout/sheet-metrics.ts'
export { Lines } from './layout/lines.ts'
export { sheetPages, sheetPagesFrom, type PrintOptions } from './layout/print.ts'
export { panesOf, viewInstructions, type Pane, type SheetWindow } from './layout/view.ts'
export { changedPlaces } from './read/changed-places.ts'
export { checksOf, withoutSource, type Check } from './read/checks.ts'
export { differencesOf, type Difference } from './read/differences.ts'
export { changeFor, copyOf, guardedParts, signedBy, snapshotFor, type CopyOf, type Guarded } from './read/for-role.ts'
export { linksIn, type LinkIn } from './read/links-in.ts'
export { markOf, marks } from './read/marks.ts'
export { placeAt, sheetAt, shownAt } from './read/places.ts'
export { readSheet, type ReadAsk, type SheetPart } from './read/read-workbook.ts'
export { searchEntries, type Entry } from './read/search-entries.ts'
export { seenSheet } from './read/seen-sheet.ts'
export { readKeyed, textForTyping, type Reading } from './changing/typed-text.ts'
export { whyNotTyped } from './changing/why-not-typed.ts'
export { trailOf, wentIn } from './changing/went.ts'
export { withoutNumbers } from './changing/lost-numbers.ts'
export { valueAt, type ValueAt } from './read/values-at.ts'

export const workbooks = new WorkbookFactory<WorkbookEdit>(sheet)
export type { PivotPage, PivotRow, PivotRows } from './read/pivot-rows.ts'
export type { ScenarioInfo } from './model/scenario-status.ts'
export type { PivotInfo } from './model/pivot-status.ts'
export type {
  WorkbookEvent,
  WorkbookHost,
  WorkbookRange,
  WorkbookSession,
  WorkbookSources,
} from './sdk/workbook-session.ts'
export { passwordEncryption, type FileProtection, type OfficeEncryption, type ProtectionRequest } from '@office/draw'
export type { RustExports, RustHost, RustModule }
