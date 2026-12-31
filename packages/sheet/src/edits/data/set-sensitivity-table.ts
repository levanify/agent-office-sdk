import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { loadFormula, storeFormula } from '../../calculator/formula-text.ts'
import { hereOf, spotsIn } from '../../changing/edit-parts.ts'
import { At, OldIsFine, RangeAddress } from '../../changing/inputs.ts'
import { BecameValues } from '../../changing/became-values.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import {
  inputCell,
  insideTable,
  putTable,
  resultsIn,
  tableFormula,
  tableReasons,
  tableWith,
  whyNotTable,
} from '../../changing/sensitivity.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locate, locateCell } from '../../changing/where.ts'
import { Write } from '../../changing/writes.ts'
import { boxIn, contains } from '../../model/boxes.ts'
import { Area, StoredFormula } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const Input = Schema.optional(Schema.NullOr(At))
export const setSensitivityTable = defineEdit<WorkbookReader, Workbook>()({
  name: 'setSensitivityTable',
  version: 1,
  role: 'editor',
  says: 'Show what a result becomes for other inputs. Excel calls it a data table. Make one, change it, or remove it',
  input: taking({
    table: Schema.optional(
      At.annotate({
        description:
          'To change or remove a table: any cell in it, a result or a cell of its edges. Left out, this makes a new one',
      }),
    ),
    range: Schema.optional(
      RangeAddress.annotate({
        description:
          'The whole table: the values along the top and down the left, and the results. For two inputs the formula stands in the corner. For one input the formulas stand along the other side',
      }),
    ),
    rowInput: Input.annotate({ description: 'The cell of the model that takes each value along the top' }),
    columnInput: Input.annotate({ description: 'The cell of the model that takes each value down the left' }),
    remove: Schema.optional(Schema.Boolean),
    keepNumbers: Schema.optional(
      Schema.Boolean.annotate({ description: 'Say true to keep the numbers of results that leave the table' }),
    ),
    mayCover: Schema.optional(
      Schema.Boolean.annotate({ description: 'Say true if the new results may take the place of filled cells' }),
    ),
    oldIsFine: OldIsFine,
  }),
  stored: record({
    sheet: SheetId,
    old: Schema.optional(Area),
    next: Schema.optional(Area),
    formula: Schema.optional(StoredFormula),
    kept: listOf(Write),
    mayCover: Schema.Boolean,
    oldIsFine: Schema.Boolean,
  }),
  refuses: tableReasons,
  resolve: (
    book,
    { table, range, rowInput, columnInput, remove = false, keepNumbers = false, mayCover = false, oldIsFine = false },
  ) => {
    const named = table === undefined ? undefined : locateCell(book, table),
      whole = range === undefined ? undefined : locate(book, range)
    if (isRefusal(named)) return named
    if (isRefusal(whole)) return whole
    const here = named ?? whole,
      old =
        named === undefined
          ? undefined
          : tableWith(named.sheet, { row: named.area.fromRow, column: named.area.fromColumn })
    if (here === undefined)
      return refuse('invalid', 'Say with "range" where the new table goes, or name one with "table"')
    if (isRefusal(old)) return old
    const { sheet } = here
    if (named !== undefined && old === undefined)
      return refuse('invalid', `${table ?? ''} is not in a sensitivity table`)
    if (whole !== undefined && whole.sheet.id !== sheet.id)
      return refuse(
        'other_sheet',
        'A sensitivity table cannot move to another sheet. Remove it, and make a new one there',
      )
    if (remove && old === undefined) return refuse('invalid', 'Name the table to remove with "table"')
    const next = remove ? undefined : whole === undefined ? old?.area : resultsIn(whole),
      box = next === undefined || isRefusal(next) ? undefined : boxIn(sheet, next)
    if (isRefusal(next)) return next
    const input = (
      said: string | null | undefined,
      was: ReturnType<typeof inputCell> | undefined,
    ): ReturnType<typeof inputCell> | undefined =>
      said === null ? undefined : said === undefined ? was : inputCell(book, sheet, said)
    const row = input(rowInput, old?.inputs.row),
      column = input(columnInput, old?.inputs.column)
    if (isRefusal(row)) return row
    if (isRefusal(column)) return column
    if (!remove && row === undefined && column === undefined)
      return refuse(
        'invalid',
        'Say which cell of the model takes the values: "rowInput" for those along the top, "columnInput" for those down the left',
      )
    if (box !== undefined && [row, column].some((r) => insideTable(sheet, box, r)))
      return refuse('invalid', 'An input has to be a cell outside the table, which the model uses')
    const formula = next === undefined ? undefined : tableFormula(book, sheet, { row, column })
    if (isRefusal(formula)) return formula
    const leaving =
      old === undefined || !keepNumbers
        ? []
        : spotsIn(sheet, old.box).filter((s) => {
            const at = boxIn(sheet, { fromRow: s.row, toRow: s.row, fromColumn: s.column, toColumn: s.column })
            return at !== undefined && (box === undefined || !contains(box, at))
          })
    const values = new BecameValues(book)
    return {
      sheet: sheet.id,
      ...(old === undefined ? {} : { old: old.area }),
      ...(next === undefined ? {} : { next }),
      ...(formula === undefined ? {} : { formula: storeFormula(formula) }),
      mayCover,
      oldIsFine,
      kept: leaving
        .filter((s) => sheet.cell(s.row, s.column) !== undefined)
        .map((s) => ({ ...s, content: values.content(sheet, s) })),
    }
  },
  check: (book, { sheet, old, next, kept, mayCover, oldIsFine }) => {
    const on = book.sheet(sheet)
    return on === undefined
      ? missing('That sheet')
      : saysNo(whyNotTable(book, on, { old, next, kept, mayCover, oldIsFine }))
  },
  touches: (book, { sheet, old, next, formula, kept }) => {
    const touches = new Touches(book),
      was = old === undefined ? undefined : hereOf(book, sheet, old),
      here = next === undefined ? undefined : hereOf(book, sheet, next)
    touches.contents(
      sheet,
      kept.map((w) => coming(w.row, w.column, w.content)),
    )
    if (was !== undefined) touches.boxes(was.sheet, [was.box], 'writes', 'content')
    if (here !== undefined) {
      touches.boxes(here.sheet, [here.box], 'writes', 'content')
      touches.boxes(
        here.sheet,
        [{ ...here.box, fromRow: here.box.fromRow - 1, fromColumn: here.box.fromColumn - 1 }],
        'uses',
        'meaning',
      )
    }
    if (formula !== undefined) touches.formulas(sheet, [loadFormula(formula)])
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, old, next, formula, kept }) =>
    undoable(book, (to) => {
      putTable(to, sheet, {
        old: old === undefined ? undefined : hereOf(book, sheet, old),
        next: next === undefined ? undefined : hereOf(book, sheet, next),
        formula: formula === undefined ? undefined : loadFormula(formula),
        kept,
      })
    }),
  example: { range: 'Revenue!J2:L4', rowInput: 'Revenue!B8', columnInput: 'Revenue!B3' },
})
