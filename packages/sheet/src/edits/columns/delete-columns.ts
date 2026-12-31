import { taking, defineEdit, isRefusal, record } from '@office/core'
import { Schema } from 'effect'
import { RangeAddress } from '../../changing/inputs.ts'
import { removeColumns } from '../../changing/lines.ts'
import { columnRuns, newColumns } from '../../changing/new-keys.ts'
import { columnBoxes, linesSaid } from '../../changing/said-lines.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { shiftReasons, whyNotRemove } from '../../changing/splitting.ts'
import { closing } from '../../changing/touching.ts'
import { ColumnRuns, countOf } from '../../changing/runs.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const deleteColumns = defineEdit<WorkbookReader, Workbook>()({
  name: 'deleteColumns',
  version: 1,
  role: 'editor',
  says: 'Delete whole columns. Formulas that used them show #REF!, and ranges around them shrink',
  input: taking({
    columns: Schema.Union([RangeAddress, Schema.Array(RangeAddress).check(Schema.isMinLength(1))]).annotate({
      description: 'Such as Revenue!B:C, or several on one sheet',
    }),
  }),
  stored: record({ sheet: SheetId, columns: ColumnRuns, fill: ColumnRuns }),
  refuses: shiftReasons,
  resolve: (book, { columns }, { ids }) => {
    const said = linesSaid(book, columns, 'columns')
    if (isRefusal(said)) return said
    const gone = columnRuns(said.sheet.columns, said.spans)
    return { sheet: said.sheet.id, columns: gone, fill: newColumns(ids, said.sheet.columns, countOf(gone)) }
  },
  check: (book, { sheet: id, columns }) => {
    const sheet = book.sheet(id),
      boxes = sheet === undefined ? undefined : columnBoxes(sheet, columns)
    return sheet === undefined || boxes === undefined
      ? missing('One of those columns')
      : saysNo(whyNotRemove(book, sheet, 'columns', boxes))
  },
  touches: (book, { sheet, columns }) => closing(book, sheet, columnBoxes(book.sheet(sheet), columns) ?? [], 'columns'),
  apply: (book, { sheet, columns, fill }) =>
    undoable(book, (to) => {
      removeColumns(to, sheet, columns, fill)
    }),
  example: { columns: 'Revenue!B:C' },
})
