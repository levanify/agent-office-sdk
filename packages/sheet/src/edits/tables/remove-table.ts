import { taking, defineEdit, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { missing } from '../../changing/refusing.ts'
import { releaseRows, rowsFreed } from '../../changing/released-rows.ts'
import { tableById, tableNamed } from '../../changing/table-shape.ts'
import { tableGone } from '../../changing/table-words.ts'
import { boxIn } from '../../model/boxes.ts'
import { SheetId, TableId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfArea, placeOfTable } from '../../model/place.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const removeTable = defineEdit<WorkbookReader, Workbook>()({
  name: 'removeTable',
  version: 1,
  role: 'editor',
  says: 'Make ordinary cells of a table. The cells stay, and formulas that use its name get addresses',
  input: taking({
    table: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300)).annotate({
      description: 'The name of the table',
    }),
  }),
  stored: record({ sheet: SheetId, table: TableId }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { table }) => {
    const found = tableNamed(book, table)
    return found === undefined
      ? refuse('deleted', `There is no table ${table}. The outline shows the tables`)
      : { sheet: found.sheet.id, table: found.table.id }
  },
  check: (book, { sheet, table }) => {
    const found = tableById(book, sheet, table)
    return found === undefined
      ? missing('That table')
      : found.sheet.parts.protection === null
        ? undefined
        : refuse('not_allowed', `The sheet ${found.sheet.name} is protected`)
  },
  touches: (book, { sheet, table }) => {
    const found = tableById(book, sheet, table)
    return [
      { writes: placeOfTable(sheet, table), what: 'existence' },
      ...(found === undefined
        ? []
        : [
            { writes: placeOfArea(sheet, found.table.area), what: 'format' } as const,
            ...rowsFreed(found.sheet, found.table),
          ]),
    ]
  },
  apply: (book, { sheet, table }) =>
    undoable(book, (to) => {
      const found = tableById(book, sheet, table)
      if (found === undefined) return
      const box = boxIn(found.sheet, found.table.area)
      tableGone(to, sheet, found.table)
      to.part(
        sheet,
        'tables',
        to.sheet(sheet).parts.tables.filter((t) => t.id !== table),
      )
      if (box !== undefined) releaseRows(to, sheet, box)
    }),
  example: { table: 'Deals' },
})
