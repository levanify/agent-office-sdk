import { defineEdit, isRefusal, record, refuse, UserText } from '@office/core'
import { z } from 'zod'
import { As, RangeAddress, Values } from '../../changing/inputs.ts'
import { amount, words } from '../../changing/lasting.ts'
import { insertRows as openRows } from '../../changing/lines.ts'
import { newRows, rowsIn } from '../../changing/new-keys.ts'
import { openingRows, rowGap, rowsLikeAbove } from '../../changing/new-lines.ts'
import { putWrites } from '../../changing/put-writes.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { RowRuns } from '../../changing/runs.ts'
import { openReasons, whyCovered, whyNotOpen } from '../../changing/splitting.ts'
import { locate } from '../../changing/where.ts'
import { keysAcross, widthOf, writesFrom, Writes } from '../../changing/writes.ts'
import { RowKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const insertRows = defineEdit<WorkbookReader, Workbook>()({
  name: 'insertRows',
  version: 1,
  role: 'editor',
  says: 'Put new rows above a row. They look like the row above them. A formula in values means the cells as you read them, before the new rows are there. For a cell of the new row, give "as" a name such as fees and write =B{fees}*3',
  input: z.strictObject({
    before: RangeAddress,
    values: Values.optional(),
    count: z
      .int()
      .min(1)
      .max(100_000)
      .optional()
      .describe('How many, when there is nothing to write in them. Left out, as many as "before" names'),
    as: As.optional(),
  }),
  stored: record({ sheet: SheetId, before: RowKey, rows: RowRuns, writes: Writes, as: UserText.optional() }),
  refuses: openReasons,
  resolve: (book, { before, values = [], count, as }, { ids, later }) => {
    const found = locate(book, before)
    if (isRefusal(found)) return found
    if (found.whole !== 'rows' && found.whole !== 'cells')
      return refuse('invalid', `Name the row to insert above, such as Revenue!14, and not "${before}"`)
    const { sheet, area, box } = found,
      named = box.toRow - box.fromRow + 1,
      rows = newRows(ids, sheet.rows, Math.max(values.length, count ?? (values.length === 0 ? named : 1))),
      keys = rowsIn(rows),
      id = sheet.id
    const made = keys.map((row, i) => ({
      as: i === 0 ? (as ?? '') : '',
      kind: 'rows' as const,
      sheet: id,
      id: '',
      row,
    }))
    const writes = writesFrom(book, values, {
      sheet: id,
      rows: keys,
      columns: keysAcross(sheet, 1, widthOf(values)),
      own: made[0],
      made,
      later,
    })
    return isRefusal(writes)
      ? writes
      : { sheet: id, before: area.fromRow, rows, writes, ...(as === undefined ? {} : { as: words(as) }) }
  },
  check: (book, { sheet: id, before, rows, writes }) => {
    const sheet = book.sheet(id),
      gap = sheet === undefined ? undefined : rowGap(sheet, before)
    return sheet === undefined || gap === undefined
      ? missing('The row to insert above')
      : saysNo(
          whyNotOpen(
            book,
            sheet,
            'rows',
            gap.at,
            rows.reduce((n, run) => n + run.count, 0),
          ) ?? whyCovered(sheet, 'rows', gap.at, writes),
        )
  },
  touches: (book, { sheet, before, writes }) => openingRows(book, sheet, before, writes),
  apply: (book, { sheet, before, rows, writes, as }) =>
    undoable(book, (to) => {
      const keys = rowsIn(rows),
        [row] = keys
      openRows(to, sheet, before, rows)
      putWrites(to, sheet, writes)
      rowsLikeAbove(to, sheet, keys)
      if (as !== undefined && row !== undefined) book.name({ as, kind: 'rows', sheet, id: String(amount(row)), row })
    }),
  example: { before: 'Revenue!14', values: [['Services', 120, '=B{services}*2']], as: 'services' },
})
