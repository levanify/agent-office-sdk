import { taking, defineEdit, duplicateKeys, isRefusal, listOf, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { RangeAddress } from '../../changing/inputs.ts'
import { removeRows } from '../../changing/lines.ts'
import { newRows, rowRuns } from '../../changing/new-keys.ts'
import { linesSaid, rowBoxes } from '../../changing/said-lines.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { shiftReasons, whyNotRemove } from '../../changing/splitting.ts'
import { locate } from '../../changing/where.ts'
import { boxIn, span } from '../../model/boxes.ts'
import { Area } from '../../model/cell.ts'
import { duplicateRows } from '../../model/duplicate-rows.ts'
import { placeOfArea } from '../../model/place.ts'
import { closing, Touches } from '../../changing/touching.ts'
import { RowRuns, countOf } from '../../changing/runs.ts'
import { ColumnKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const deleteRows = defineEdit<WorkbookReader, Workbook>()({
  name: 'deleteRows',
  version: 1,
  role: 'editor',
  says: 'Delete whole rows. Formulas that used them show #REF!, and ranges around them shrink',
  input: taking({
    rows: Schema.Union([RangeAddress, Schema.Array(RangeAddress).check(Schema.isMinLength(1))]).annotate({
      description: 'Such as Revenue!5:7, or several on one sheet',
    }),
    duplicates: Schema.optional(
      duplicateKeys.annotate({ description: 'For a cell range. Preview with fetch object and duplicates' }),
    ),
  }),
  stored: record({
    sheet: SheetId,
    rows: RowRuns,
    fill: RowRuns,
    compared: Schema.optional(Area),
    keys: Schema.optional(listOf(ColumnKey)),
  }),
  refuses: shiftReasons,
  resolve: (book, { rows, duplicates }, { ids }) => {
    if (duplicates !== undefined) {
      if (typeof rows !== 'string') return refuse('invalid', 'Select one range to remove duplicates')
      const where = locate(book, rows)
      if (isRefusal(where)) return where
      const { sheet, box, area } = where,
        plan = duplicateRows(sheet, box, duplicates)
      if (isRefusal(plan)) return plan
      if (plan.removed.length === 0) return refuse('invalid', 'There are no duplicate rows in this selection')
      const gone = rowRuns(
        sheet.rows,
        plan.removed.map(({ row }) => [row, row]),
      )
      return {
        sheet: sheet.id,
        rows: gone,
        fill: newRows(ids, sheet.rows, countOf(gone)),
        compared: area,
        keys: plan.keys,
      }
    }
    const said = linesSaid(book, rows, 'rows')
    if (isRefusal(said)) return said
    const gone = rowRuns(said.sheet.rows, said.spans)
    return { sheet: said.sheet.id, rows: gone, fill: newRows(ids, said.sheet.rows, countOf(gone)) }
  },
  check: (book, { sheet: id, rows }) => {
    const sheet = book.sheet(id),
      boxes = sheet === undefined ? undefined : rowBoxes(sheet, rows)
    return sheet === undefined || boxes === undefined
      ? missing('One of those rows')
      : saysNo(whyNotRemove(book, sheet, 'rows', boxes))
  },
  touches: (book, { sheet: id, rows, compared, keys = [] }) => {
    const sheet = book.sheet(id),
      changes = closing(book, id, rowBoxes(sheet, rows) ?? [], 'rows'),
      box = compared === undefined || sheet === undefined ? undefined : boxIn(sheet, compared)
    if (compared === undefined || sheet === undefined || box === undefined) return changes
    const touches = new Touches(book)
    touches.formulas(
      id,
      span(box.fromRow, box.toRow).flatMap((at) => {
        const row = sheet.rows.keyAt(at)
        return row === undefined ? [] : keys.flatMap((column) => sheet.cell(row, column)?.formula ?? [])
      }),
    )
    touches.uses(placeOfArea(id, compared), 'content')
    touches.take(changes)
    return touches.done({ uses: placeOfArea(id, compared), what: 'content' })
  },
  apply: (book, { sheet, rows, fill }) =>
    undoable(book, (to) => {
      removeRows(to, sheet, rows, fill)
    }),
  example: { rows: 'Revenue!5:7' },
})
