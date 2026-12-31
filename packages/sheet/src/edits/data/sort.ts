import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { filterPlace } from '../../changing/filter-place.ts'
import { OldIsFine, RangeAddress } from '../../changing/inputs.ts'
import { rowsIn } from '../../changing/new-keys.ts'
import { saysNo } from '../../changing/refusing.ts'
import { RowRuns } from '../../changing/runs.ts'
import { sortInto } from '../../changing/sort-rows.ts'
import { runsInOrder, sortedRows, sortKeys, sortReasons, whyNotSort } from '../../changing/sorting.ts'
import { Touches } from '../../changing/touching.ts'
import { areaIn } from '../../model/boxes.ts'
import { Area } from '../../model/cell.ts'
import { ColumnKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const colour = Schema.optional(Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)))
export const sort = defineEdit<WorkbookReader, Workbook>()({
  name: 'sort',
  version: 1,
  role: 'editor',
  says: 'Sort visible rows by value, displayed fill or font colour. Repeat a column for a palette. Matches first unless descending',
  input: taking({
    range: RangeAddress.annotate({ description: 'The name of a table, or a range such as Deals!A1:D20' }),
    by: Schema.Array(
      taking({
        column: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300)).annotate({
          description: 'A heading or a letter',
        }),
        descending: Schema.optional(Schema.Boolean),
        fill: colour,
        font: colour,
      }),
    ).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
    headings: Schema.optional(
      Schema.Boolean.annotate({ description: 'Whether the first row holds headings, which stay. true is the default' }),
    ),
    oldIsFine: OldIsFine,
  }),
  stored: record({
    sheet: SheetId,
    area: Area,
    order: RowRuns,
    clipLinks: Schema.optional(Schema.Literal(true)),
    by: listOf(record({ column: ColumnKey, down: Schema.Boolean })),
    oldIsFine: Schema.optional(Schema.Boolean),
  }),
  refuses: sortReasons,
  resolve: (book, { range, by, headings = true, oldIsFine }) => {
    const found = filterPlace(book, range)
    if (isRefusal(found)) return found
    const { sheet, box, table } = found,
      data = table === undefined && !headings ? box : found.data,
      keys = sortKeys(sheet, box, by, table === undefined ? headings : table.headings),
      used = { ...data, toRow: Math.max(data.fromRow, Math.min(data.toRow, sheet.used.rows)) },
      area = areaIn(sheet, used)
    if (isRefusal(keys)) return keys
    if (area === undefined) return refuse('invalid', 'There is nothing to sort')
    return {
      sheet: sheet.id,
      area,
      clipLinks: true as const,
      order: runsInOrder(sortedRows(book, sheet, used, keys)),
      by: keys.map(({ column, down }) => ({ column, down })),
      ...(oldIsFine === true ? { oldIsFine } : {}),
    }
  },
  check: (book, { sheet, area, order, by, oldIsFine = false }) =>
    within(hereOf(book, sheet, area), 'That range', (here) =>
      rowsIn(order).some((r) => here.sheet.rows.positionOf(r) === undefined)
        ? refuse('deleted', 'A row of this range is not there any more. Sort it again')
        : saysNo(whyNotSort(book, here, by, oldIsFine)),
    ),
  touches: (book, { sheet, area }) => {
    const here = hereOf(book, sheet, area),
      touches = new Touches(book)
    if (here !== undefined) {
      touches.notes(here.sheet, [here.box])
      touches.linksAndRules(here.sheet, [here.box])
      for (const what of ['content', 'format', 'meaning', 'existence'] as const)
        touches.boxes(here.sheet, [here.box], 'writes', what)
    }
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, order, clipLinks }) =>
    undoable(book, (to) => {
      const here = hereOf(book, sheet, area)
      if (here !== undefined) sortInto(to, sheet, here.box, rowsIn(order), clipLinks === true)
    }),
  example: { range: 'Deals', by: [{ column: 'Price', descending: true }] },
})
