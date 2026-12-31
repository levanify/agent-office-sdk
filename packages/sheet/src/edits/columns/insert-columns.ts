import { taking, defineEdit, isRefusal, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { As, RangeAddress, Values } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { insertColumns as openColumns } from '../../changing/lines.ts'
import { columnsIn, newColumns } from '../../changing/new-keys.ts'
import { columnGap, columnsLikeLeft, openingColumns } from '../../changing/new-lines.ts'
import { headColumns, putWrites } from '../../changing/put-writes.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { ColumnRuns } from '../../changing/runs.ts'
import { openReasons, whyCovered, whyNotOpen } from '../../changing/splitting.ts'
import { locate } from '../../changing/where.ts'
import { keysDown, widthOf, writesFrom, Writes } from '../../changing/writes.ts'
import { ColumnKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const insertColumns = defineEdit<WorkbookReader, Workbook>()({
  name: 'insertColumns',
  version: 1,
  role: 'editor',
  says: 'Put new columns to the left of a column. They look like the column on their left',
  input: taking({
    before: RangeAddress,
    values: Schema.optional(Values),
    count: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(10_000)).annotate({
        description: 'How many, when there is nothing to write in them. Left out, as many as "before" names',
      }),
    ),
    as: Schema.optional(As),
  }),
  stored: record({
    sheet: SheetId,
    before: ColumnKey,
    columns: ColumnRuns,
    writes: Writes,
    as: Schema.optional(UserText),
  }),
  refuses: openReasons,
  resolve: (book, { before, values = [], count, as }, { ids, later }) => {
    const found = locate(
      book,
      /![A-Za-z]{1,3}$/.test(before) ? `${before}:${before.slice(before.lastIndexOf('!') + 1)}` : before,
    )
    if (isRefusal(found)) return found
    if (found.whole !== 'columns' && found.whole !== 'cells')
      return refuse('invalid', `Name the column to insert beside, such as Revenue!D:D, and not "${before}"`)
    const { sheet, area, box } = found,
      named = box.toColumn - box.fromColumn + 1,
      columns = newColumns(ids, sheet.columns, Math.max(widthOf(values), count ?? (values.length === 0 ? named : 1))),
      keys = columnsIn(columns),
      id = sheet.id
    const made = keys.map((column, i) => ({
      as: i === 0 ? (as ?? '') : '',
      kind: 'columns' as const,
      sheet: id,
      id: '',
      column,
    }))
    const writes = writesFrom(book, values, {
      sheet: id,
      rows: keysDown(sheet, 1, values.length),
      columns: keys,
      own: made[0],
      made,
      later,
    })
    return isRefusal(writes)
      ? writes
      : { sheet: id, before: area.fromColumn, columns, writes, ...(as === undefined ? {} : { as: words(as) }) }
  },
  check: (book, { sheet: id, before, columns, writes }) => {
    const sheet = book.sheet(id),
      gap = sheet === undefined ? undefined : columnGap(sheet, before)
    return sheet === undefined || gap === undefined
      ? missing('The column to insert beside')
      : saysNo(
          whyNotOpen(
            book,
            sheet,
            'columns',
            gap.at,
            columns.reduce((n, run) => n + run.count, 0),
          ) ?? whyCovered(sheet, 'columns', gap.at, writes),
        )
  },
  touches: (book, { sheet, before, columns, writes }) =>
    openingColumns(book, sheet, before, columnsIn(columns), writes),
  apply: (book, { sheet, before, columns, writes, as }) =>
    undoable(book, (to) => {
      const keys = columnsIn(columns),
        [column] = keys
      openColumns(to, sheet, before, columns)
      putWrites(to, sheet, writes)
      columnsLikeLeft(to, sheet, keys)
      headColumns(to, sheet, keys)
      if (as !== undefined && column !== undefined)
        book.name({ as, kind: 'columns', sheet, id: String(column), column })
    }),
  example: { before: 'Revenue!D:D', values: [['FY27'], ['=C2*1.1']], as: 'next' },
})
